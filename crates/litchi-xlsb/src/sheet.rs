#![allow(
    clippy::cast_possible_truncation,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation to this codec boundary"
)]

//! Worksheet implementation for XLSB files

use crate::comments::Record;
use crate::conditional_formatting::Formatting;
use crate::hyperlinks::Hyperlink;
use crate::merged_cells::MergedCell;
use crate::package::PackageError;
use crate::package::cell::Cell;
use crate::package::data_validation::{Settings, Validation};
use crate::package::scenarios::Manager;
use crate::package::web_extension_bindings::Binding;
use crate::slicer;
use litchi_core::sheet::{Cell as SheetCell, CellValue, Worksheet as SheetWorksheet};

type Result<T> = std::result::Result<T, PackageError>;
use litchi_sheet::view::View;
use std::borrow::Cow;
use std::collections::BTreeMap;
use std::sync::Arc;

pub(crate) mod features;
pub mod read;
/// Checked sparse worksheet reads over the zero-based XLSB grid.
/// Part-level worksheet settings edits.
pub mod settings;
mod weight;

pub use features::{FeatureSet, Features};
pub use read::Cells;

// Sheet metadata is shared by eager and source-backed workbook views.  Keep
// the ordinary vocabulary under this public sheet namespace; native tab IDs,
// relationship IDs, and part names stay in the raw layer.
pub use crate::workbook::CellCursor;
pub use crate::workbook::catalog::{Kind, Selector, State, Tab};
pub use litchi_core::Position;
pub use litchi_sheet::{Area, At, Rect};

/// An immutable, cheaply cloned snapshot of one XLSB worksheet grid.
///
/// A grid owns an `Arc` to the fully decoded worksheet. It remains usable
/// after the workbook's bounded worksheet cache evicts its entry and after a
/// source-backed workbook is dropped. Grid methods operate only on this
/// captured snapshot; source and execution fences belong to the owner method
/// that created it.
#[derive(Clone)]
pub struct Grid {
    worksheet: Arc<Worksheet>,
}

const _: () = {
    const fn assert_send_sync<T: Send + Sync>() {}
    assert_send_sync::<Grid>();
};

impl Grid {
    pub(crate) fn from_arc(worksheet: Arc<Worksheet>) -> Self {
        Self { worksheet }
    }

    /// Borrow the decoded worksheet snapshot retained by this grid.
    ///
    /// This accessor is intended for format adapters that need the existing
    /// XLSB semantic worksheet methods. It does not expose package identity or
    /// any source-backed owner.
    pub fn worksheet(&self) -> &Worksheet {
        &self.worksheet
    }

    /// Borrow one stored cell by a checked zero-based coordinate or A1 label.
    pub fn cell_at<'a>(
        &self,
        at: impl Into<At<'a>>,
    ) -> crate::package::error::Result<Option<&Cell>> {
        self.worksheet.cell_at(at)
    }

    /// Lazily borrow stored cells inside a checked zero-based half-open range.
    pub fn cells_in<'a>(
        &self,
        area: impl Into<Area<'a>>,
    ) -> crate::package::error::Result<Cells<'_>> {
        self.worksheet.cells_in(area)
    }

    /// Number of stored cell records in this snapshot.
    #[must_use]
    pub fn stored_cell_count(&self) -> usize {
        self.worksheet.cells.len()
    }

    /// The worksheet name retained in this snapshot.
    #[must_use]
    pub fn name(&self) -> &str {
        SheetWorksheet::name(self.worksheet.as_ref())
    }

    /// Inclusive zero-based worksheet dimensions, if it contains stored cells.
    #[must_use]
    pub fn dimensions(&self) -> Option<(u32, u32, u32, u32)> {
        SheetWorksheet::dimensions(self.worksheet.as_ref())
            .map(|(a, b, c, d)| (a - 1, b - 1, c - 1, d - 1))
    }

    /// Number of logical rows represented by this worksheet.
    #[must_use]
    pub fn row_count(&self) -> usize {
        SheetWorksheet::row_count(self.worksheet.as_ref())
    }

    /// Number of logical columns represented by this worksheet.
    #[must_use]
    pub fn column_count(&self) -> usize {
        SheetWorksheet::column_count(self.worksheet.as_ref())
    }

    /// Repairs recorded while the worksheet stream and its adjuncts were read.
    #[must_use]
    pub fn tolerance_report(&self) -> &crate::leniency::ToleranceReport {
        self.worksheet.tolerance_report()
    }

    /// Compute the logical retained weight charged to the worksheet cache.
    ///
    /// Cache publication computes this value once, before publication. A
    /// normal grid construction remains constant time with respect to the
    /// worksheet size; callers that explicitly request accounting opt into
    /// this traversal.
    #[must_use]
    pub fn retained_weight(&self) -> usize {
        self.worksheet.retained_bytes()
    }
}

impl std::fmt::Debug for Grid {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Grid")
            .field("stored_cells", &self.stored_cell_count())
            .field("dimensions", &self.dimensions())
            .finish_non_exhaustive()
    }
}

/// Width, style, visibility, and outline metadata for an XLSB column range.
#[derive(Debug, Clone, PartialEq)]
pub struct ColumnInfo {
    /// First zero-based column covered by this record.
    pub first_column: u32,
    /// Last zero-based column covered by this record, inclusive.
    pub last_column: u32,
    /// Width in standard-digit character units.
    pub width: f64,
    /// Zero-based default cell-XF index for the covered columns.
    pub style_id: u32,
    /// Whether the columns are hidden.
    pub hidden: bool,
    /// Whether the width differs from the worksheet default.
    pub user_set_width: bool,
    /// Whether the width was adjusted to fit cell contents.
    pub best_fit: bool,
    /// Whether cells show phonetic information by default.
    pub show_phonetic: bool,
    /// Outline level from 0 through 7.
    pub outline_level: u8,
    /// Whether this outline group is collapsed.
    pub collapsed: bool,
}

/// Formatting, visibility, and occupied-column metadata for an XLSB row.
#[derive(Debug, Clone, PartialEq)]
pub struct RowInfo {
    /// Zero-based row index.
    pub row: u32,
    /// Applied row style, absent when `fGhostDirty` is clear.
    pub style_id: Option<u32>,
    /// Custom height in points, absent when `fUnsynced` is clear.
    pub height: Option<f64>,
    /// Whether extra top-border ascender padding is allocated.
    pub extra_ascender: bool,
    /// Whether extra bottom-border descender padding is allocated.
    pub extra_descender: bool,
    /// Outline level from 0 through 7.
    pub outline_level: u8,
    /// Whether preceding child rows are collapsed.
    pub collapsed: bool,
    /// Whether this row is hidden.
    pub hidden: bool,
    /// Whether cells show phonetic information by default.
    pub show_phonetic: bool,
    /// Inclusive occupied-column spans, one per 1,024-column segment.
    pub column_spans: Vec<(u32, u32)>,
}

/// Cell range governed by a worksheet AutoFilter.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AutoFilter {
    /// First zero-based row, inclusive.
    pub first_row: u32,
    /// Last zero-based row, inclusive.
    pub last_row: u32,
    /// First zero-based column, inclusive.
    pub first_column: u32,
    /// Last zero-based column, inclusive.
    pub last_column: u32,
}

/// Worksheet protection state and permissions from `BrtSheetProtection`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SheetProtection {
    /// Legacy password verifier, absent when the stored value is zero.
    pub password_hash: Option<u16>,
    /// Whether the worksheet and locked-cell contents are protected.
    pub locked: bool,
    pub allow_edit_objects: bool,
    pub allow_edit_scenarios: bool,
    pub allow_format_cells: bool,
    pub allow_format_columns: bool,
    pub allow_format_rows: bool,
    pub allow_insert_columns: bool,
    pub allow_insert_rows: bool,
    pub allow_insert_hyperlinks: bool,
    pub allow_delete_columns: bool,
    pub allow_delete_rows: bool,
    pub allow_select_locked_cells: bool,
    pub allow_sort: bool,
    pub allow_auto_filter: bool,
    pub allow_pivot_tables: bool,
    pub allow_select_unlocked_cells: bool,
}

/// Strong password-verifier metadata from `BrtSheetProtectionIso`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct StrongProtection {
    /// Number of password-hash iterations, at most 10,000,000.
    pub spin_count: u32,
    /// Calculated password hash bytes.
    pub hash: Vec<u8>,
    /// Salt bytes used to calculate the hash.
    pub salt: Vec<u8>,
    /// Hash algorithm name, such as `SHA-512`.
    pub algorithm: String,
}

/// XLSB worksheet implementation
#[derive(Clone)]
pub struct Worksheet {
    name: String,
    cells: BTreeMap<(u32, u32), Cell>,
    pub(crate) has_what_if_tables: bool,
    max_row: u32,
    max_col: u32,
    merged_cells: Vec<MergedCell>,
    hyperlinks: Vec<Hyperlink>,
    comments: Vec<Record>,
    column_infos: Vec<ColumnInfo>,
    row_infos: Vec<RowInfo>,
    auto_filter: Option<AutoFilter>,
    sheet_protection: Option<SheetProtection>,
    strong_sheet_protection: Option<StrongProtection>,
    data_validations: Vec<Validation>,
    data_validation_settings: Option<Settings>,
    data_validation14_settings: Option<Settings>,
    conditional_formattings: Vec<Formatting>,
    web_extension_bindings: Vec<Binding>,
    views: Vec<View>,
    scenarios: Option<Manager>,
    slicers: Option<slicer::Views>,
    timelines: Option<crate::timeline::Views>,
    sparkline_groups: Option<crate::sparkline::Groups>,
    tolerance: crate::leniency::ToleranceReport,
}

impl std::fmt::Debug for Worksheet {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Worksheet")
            .field("stored_cells", &self.cells.len())
            .field("max_row", &self.max_row)
            .field("max_column", &self.max_col)
            .field("merged_ranges", &self.merged_cells.len())
            .finish_non_exhaustive()
    }
}

impl Worksheet {
    /// Create a new worksheet
    pub fn new(name: String) -> Self {
        Worksheet {
            name,
            cells: BTreeMap::new(),
            has_what_if_tables: false,
            max_row: 0,
            max_col: 0,
            merged_cells: Vec::new(),
            hyperlinks: Vec::new(),
            comments: Vec::new(),
            column_infos: Vec::new(),
            row_infos: Vec::new(),
            auto_filter: None,
            sheet_protection: None,
            strong_sheet_protection: None,
            data_validations: Vec::new(),
            data_validation_settings: None,
            data_validation14_settings: None,
            conditional_formattings: Vec::new(),
            web_extension_bindings: Vec::new(),
            views: Vec::new(),
            scenarios: None,
            slicers: None,
            timelines: None,
            sparkline_groups: None,
            tolerance: crate::leniency::ToleranceReport::default(),
        }
    }

    /// Every repair applied while this worksheet's stream was parsed.
    ///
    /// Workbook-scope repairs (workbook stream, styles) are reported by the
    /// owning workbook instead. An empty report means the worksheet stream
    /// conformed; see [`crate::leniency`] for the repair contract.
    #[must_use]
    pub fn tolerance_report(&self) -> &crate::leniency::ToleranceReport {
        &self.tolerance
    }

    /// The report under construction, for adjunct parts (comments) parsed
    /// after the worksheet stream itself.
    pub(crate) fn tolerance_report_mut(&mut self) -> &mut crate::leniency::ToleranceReport {
        &mut self.tolerance
    }

    /// Attach the repairs recorded while this worksheet's stream was parsed.
    pub(crate) fn set_tolerance_report(&mut self, report: crate::leniency::ToleranceReport) {
        self.tolerance = report;
    }

    /// Add a cell to the worksheet
    /// The coordinate of the first stored cell after `after` in row-major
    /// order (the first stored cell for `None`), in O(log n): the cell
    /// cursor's walk of a complete grid.
    pub(crate) fn cell_after(&self, after: Option<(u32, u32)>) -> Option<(u32, u32)> {
        use std::ops::Bound;
        let start = after.map_or(Bound::Unbounded, Bound::Excluded);
        self.cells
            .range((start, Bound::Unbounded))
            .next()
            .map(|(at, _)| *at)
    }

    pub fn add_cell(&mut self, cell: Cell) {
        let pos = (cell.row(), cell.column());
        self.max_row = self.max_row.max(cell.row());
        self.max_col = self.max_col.max(cell.column());
        self.cells.insert(pos, cell);
    }

    /// Get cell at position
    #[inline]
    pub fn get_cell(&self, row: u32, col: u32) -> Option<&Cell> {
        self.cells.get(&(row, col))
    }

    /// Borrow stored cells in row-major order. Cloning the iterator saves a
    /// position for a second pass without copying cells or seeking by key.
    pub(crate) fn ordered_cells(&self) -> impl Iterator<Item = &Cell> + Clone {
        self.cells.values()
    }

    /// Add a merged cell range
    pub fn add_merged_cell(&mut self, merged: MergedCell) {
        self.merged_cells.push(merged);
    }

    /// Add a hyperlink
    pub fn add_hyperlink(&mut self, hyperlink: Hyperlink) {
        self.hyperlinks.push(hyperlink);
    }

    /// Add a comment
    pub fn add_comment(&mut self, comment: Record) {
        self.comments.push(comment);
    }

    pub(crate) fn set_column_infos(&mut self, infos: Vec<ColumnInfo>) {
        self.column_infos = infos;
    }

    pub(crate) fn set_row_infos(&mut self, infos: Vec<RowInfo>) {
        self.row_infos = infos;
    }

    pub(crate) fn set_auto_filter(&mut self, auto_filter: Option<AutoFilter>) {
        self.auto_filter = auto_filter;
    }

    pub(crate) fn set_sheet_protection(&mut self, sheet_protection: Option<SheetProtection>) {
        self.sheet_protection = sheet_protection;
    }

    pub(crate) fn set_strong_sheet_protection(&mut self, protection: Option<StrongProtection>) {
        self.strong_sheet_protection = protection;
    }

    pub(crate) fn set_data_validations(
        &mut self,
        settings: Option<Settings>,
        extension14_settings: Option<Settings>,
        validations: Vec<Validation>,
    ) {
        self.data_validation_settings = settings;
        self.data_validation14_settings = extension14_settings;
        self.data_validations = validations;
    }

    pub(crate) fn set_conditional_formattings(&mut self, conditional_formattings: Vec<Formatting>) {
        self.conditional_formattings = conditional_formattings;
    }

    pub(crate) fn set_web_extension_bindings(&mut self, bindings: Vec<Binding>) {
        self.web_extension_bindings = bindings;
    }

    pub(crate) fn set_views(&mut self, views: Vec<View>) {
        self.views = views;
    }

    pub(crate) fn set_scenarios(&mut self, scenarios: Option<Manager>) {
        self.scenarios = scenarios;
    }

    pub(crate) fn set_slicers(&mut self, slicers: Option<slicer::Views>) {
        self.slicers = slicers;
    }

    pub(crate) fn set_timelines(&mut self, timelines: Option<crate::timeline::Views>) {
        self.timelines = timelines;
    }

    pub(crate) fn set_sparkline_groups(&mut self, groups: Option<crate::sparkline::Groups>) {
        self.sparkline_groups = groups;
    }

    /// Get all merged cells
    pub fn merged_cells(&self) -> &[MergedCell] {
        &self.merged_cells
    }

    /// Get all hyperlinks
    pub fn hyperlinks(&self) -> &[Hyperlink] {
        &self.hyperlinks
    }

    /// Get all comments
    pub fn comments(&self) -> &[Record] {
        &self.comments
    }

    /// Column-range formatting and visibility records in stream order.
    pub fn column_infos(&self) -> &[ColumnInfo] {
        &self.column_infos
    }

    /// Row formatting, visibility, and occupied-column records in row order.
    pub fn row_infos(&self) -> &[RowInfo] {
        &self.row_infos
    }

    /// Worksheet AutoFilter range, if present.
    pub fn auto_filter(&self) -> Option<AutoFilter> {
        self.auto_filter
    }

    /// Worksheet protection state and allowed operations, if enabled.
    pub fn sheet_protection(&self) -> Option<SheetProtection> {
        self.sheet_protection
    }

    /// Strong password-verifier metadata, if the ISO protection record exists.
    pub fn strong_sheet_protection(&self) -> Option<&StrongProtection> {
        self.strong_sheet_protection.as_ref()
    }

    /// Worksheet data-validation rules in stream order.
    pub fn data_validations(&self) -> &[Validation] {
        &self.data_validations
    }

    /// Worksheet-level UI settings for classic data validation.
    pub fn data_validation_settings(&self) -> Option<Settings> {
        self.data_validation_settings
    }

    /// Worksheet-level UI settings for Office 2013 data validation.
    pub fn data_validation14_settings(&self) -> Option<Settings> {
        self.data_validation14_settings
    }

    /// Conditional-formatting blocks in worksheet stream order.
    pub fn conditional_formattings(&self) -> &[Formatting] {
        &self.conditional_formattings
    }

    /// Inert Office Add-in range bindings in worksheet stream order.
    pub fn web_extension_bindings(&self) -> &[Binding] {
        &self.web_extension_bindings
    }

    /// Sheet views (zoom, panes, selections) in worksheet stream order.
    ///
    /// The view model is shared with XLSX worksheets; see
    /// [`litchi_sheet::view::View`].
    pub fn views(&self) -> &[View] {
        &self.views
    }

    /// Whether the worksheet contains what-if data tables (`BrtTable`).
    /// Their result cells expose the saved values.
    pub fn has_what_if_tables(&self) -> bool {
        self.has_what_if_tables
    }

    /// The worksheet's inert Scenario Manager snapshot, if present.
    ///
    /// Scenario values are metadata only; litchi never substitutes them into
    /// cells or recalculates the workbook.
    pub fn scenarios(&self) -> Option<&Manager> {
        self.scenarios.as_ref()
    }

    /// The worksheet's inert XLSB slicer views, if present.
    pub fn slicers(&self) -> Option<&slicer::Views> {
        self.slicers.as_ref()
    }

    /// The worksheet's inert XLSB timeline views, if present.
    pub fn timelines(&self) -> Option<&crate::timeline::Views> {
        self.timelines.as_ref()
    }

    /// The worksheet's ordered, inert sparkline groups, if present.
    ///
    /// Formula tokens are retained as metadata and are never evaluated or
    /// used to fetch an external target.
    pub fn sparkline_groups(&self) -> Option<&crate::sparkline::Groups> {
        self.sparkline_groups.as_ref()
    }
}

fn trait_cell_position(row: u32, column: u32) -> Result<(u32, u32)> {
    if !(1..=1_048_576).contains(&row) || !(1..=16_384).contains(&column) {
        return Err(PackageError::InvalidCellReference(
            "coordinates are outside the one-based XLSB grid",
        ));
    }
    Ok((row - 1, column - 1))
}

impl SheetWorksheet for Worksheet {
    /// Stored cells are borrowed; an absent position reads as an owned
    /// empty cell.
    type Error = PackageError;
    type Cell<'a> = Cow<'a, Cell>;
    type Cells<'a> = StoredCells<'a>;
    type Rows<'a> = Rows<'a>;

    fn name(&self) -> &str {
        &self.name
    }

    fn row_count(&self) -> usize {
        (self.max_row + 1) as usize
    }

    fn column_count(&self) -> usize {
        (self.max_col + 1) as usize
    }

    fn dimensions(&self) -> Option<(u32, u32, u32, u32)> {
        if self.cells.is_empty() {
            None
        } else {
            Some((1, 1, self.max_row + 1, self.max_col + 1))
        }
    }

    fn cell(&self, row: u32, column: u32) -> Result<Cow<'_, Cell>> {
        let (row, column) = trait_cell_position(row, column)?;
        match self.cells.get(&(row, column)) {
            Some(cell) => Ok(Cow::Borrowed(cell)),
            // Return empty cell for missing positions
            None => Ok(Cow::Owned(Cell::new(row, column, CellValue::Empty))),
        }
    }

    fn cell_by_coordinate(&self, coordinate: &str) -> Result<Cow<'_, Cell>> {
        let (row, col) = crate::package::utils::parse_cell_reference(coordinate)?;
        if row >= 1_048_576 || col >= 16_384 {
            return Err(PackageError::InvalidCellReference(
                "coordinates are outside the one-based XLSB grid",
            ));
        }
        self.cell(row + 1, col + 1)
    }

    fn cells(&self) -> StoredCells<'_> {
        StoredCells {
            cells: self.cells.values(),
        }
    }

    fn rows(&self) -> Rows<'_> {
        Rows {
            worksheet: self,
            current_row: 0,
        }
    }

    fn row(&self, row_idx: usize) -> Result<Cow<'_, [CellValue]>> {
        let row_idx = row_idx as u32;
        let mut row_data = Vec::new();

        for col in 0..=self.max_col {
            match self.cells.get(&(row_idx, col)) {
                Some(cell) => row_data.push(cell.value().clone()),
                None => row_data.push(CellValue::Empty),
            }
        }

        Ok(Cow::Owned(row_data))
    }

    fn cell_value(&self, row: u32, column: u32) -> Result<Cow<'_, CellValue>> {
        let (row, column) = trait_cell_position(row, column)?;
        match self.cells.get(&(row, column)) {
            Some(cell) => Ok(Cow::Borrowed(cell.value())),
            None => Ok(Cow::Borrowed(CellValue::EMPTY)),
        }
    }
}

/// The stored cells of an eager XLSB worksheet, in row-major order: the
/// iterator [`Worksheet::cells`](SheetWorksheet::cells) returns.
pub struct StoredCells<'a> {
    cells: std::collections::btree_map::Values<'a, (u32, u32), Cell>,
}

impl<'a> Iterator for StoredCells<'a> {
    type Item = Result<Cow<'a, Cell>>;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        self.cells.next().map(|cell| Ok(Cow::Borrowed(cell)))
    }
}

/// The rows of an eager XLSB worksheet: the iterator
/// [`Worksheet::rows`](SheetWorksheet::rows) returns.
pub struct Rows<'a> {
    worksheet: &'a Worksheet,
    current_row: usize,
}

impl<'a> Iterator for Rows<'a> {
    type Item = Result<Cow<'a, [CellValue]>>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.current_row >= self.worksheet.row_count() {
            None
        } else {
            let result = self.worksheet.row(self.current_row);
            self.current_row += 1;
            Some(result)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cells_iterator_preserves_row_column_order() {
        let mut worksheet = Worksheet::new("Sheet1".to_string());
        worksheet.add_cell(Cell::new(2, 1, CellValue::Int(21)));
        worksheet.add_cell(Cell::new(0, 3, CellValue::Int(3)));
        worksheet.add_cell(Cell::new(0, 1, CellValue::Int(1)));

        let mut cells = worksheet.cells();
        let mut coordinates = Vec::new();
        let mut values = Vec::new();
        while let Some(cell) = cells.next() {
            let cell = cell.unwrap();
            coordinates.push((cell.row(), cell.column()));
            values.push(cell.value().clone());
        }

        assert_eq!(coordinates, [(1, 2), (1, 4), (3, 2)]);
        assert_eq!(
            values,
            [CellValue::Int(1), CellValue::Int(3), CellValue::Int(21)]
        );
        assert!(cells.next().is_none());
    }

    #[test]
    fn empty_cells_iterator_is_exhausted() {
        let worksheet = Worksheet::new("Empty".to_string());

        assert!(worksheet.cells().next().is_none());
    }

    #[test]
    fn cells_iterator_returns_clones_and_observes_replacement() {
        let mut worksheet = Worksheet::new("Sheet1".to_string());
        worksheet.add_cell(Cell::new(0, 0, CellValue::Int(1)));

        let original_value = {
            let mut cells = worksheet.cells();
            cells.next().unwrap().unwrap().value().clone()
        };
        worksheet.add_cell(Cell::new(0, 0, CellValue::Int(2)));

        assert_eq!(original_value, CellValue::Int(1));
        let mut cells = worksheet.cells();
        let replacement = cells.next().unwrap().unwrap();
        assert_eq!(replacement.value(), &CellValue::Int(2));
        assert!(cells.next().is_none());
    }
}
