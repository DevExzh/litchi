//! Worksheet implementation for XLS files

mod cell_map;
pub(crate) use cell_map::BlankFormats;
pub use cell_map::{StoredCellView, StoredCellViews};
pub mod layout;

use crate::autofilter::{AutoFilterColumn, AutoFilterInfo, SortInfo};
use crate::cell::Cell;
use crate::comments::Comment;
use crate::conditional_format::ConditionalFormatting;
use crate::error::{Error, Result};
use crate::formula_metadata::array::Owner as ArrayFormula;
use crate::hyperlinks::Hyperlink;
use crate::layout::{Column, Row};
use crate::merged_cells::MergedCellRange;
use crate::number_format::{ExtendedFormat, Formatting, NumberFormat};
use crate::page_setup::PageSetup;
use crate::pivot_table::PivotTable;
use crate::protection::SheetProtection;
use crate::view::View;
use crate::writer::sort::Config;
use litchi_core::sheet::{Cell as SheetCell, CellValue, Worksheet as WorksheetTrait};
use std::borrow::Cow;
use std::collections::BTreeMap;
use std::sync::Arc;

use super::data_validation::{DataValidationRule, DataValidationSettings};

/// XLS worksheet implementation
#[derive(Debug, Clone)]
pub struct Worksheet {
    name: String,
    /// Decoded worksheets have no whole-sheet serialization path. Public
    /// create-only mutators therefore refuse rather than accepting edits that
    /// a caller could only drop.
    source_bound: bool,
    cells: cell_map::CellMap,
    array_formulas: Vec<Arc<ArrayFormula>>,
    /// Shared-formula templates (`ShrFmla`), ordered by anchor cell.
    shared_formulas: Vec<crate::shared_formula::SharedFormula>,
    max_row: u32,
    max_col: u32,
    dimensions_declared: bool,
    /// Shared string table (Arc for zero-copy sharing across worksheets)
    shared_strings: Option<Arc<Vec<String>>>,
    /// Rich-text and phonetic metadata parallel to the shared string table.
    shared_string_properties: Option<Arc<Vec<Option<Box<crate::records::SharedStringProperties>>>>>,
    /// Merged cell ranges (MERGECELLS records)
    merged_cells: Vec<MergedCellRange>,
    /// Hyperlinks (HLINK records)
    hyperlinks: Vec<Hyperlink>,
    /// Comments/notes (NOTE records)
    comments: Vec<Comment>,
    /// `AutoFilter` configuration (AUTOFILTERINFO + AUTOFILTER records)
    autofilter: Option<AutoFilterInfo>,
    /// Sort configuration (SORT record)
    sort_info: Option<SortInfo>,
    /// Extended sort configuration (SORTDATA + CONTINUEFRT12 records)
    sort_data: Option<Config>,
    /// Whether the sheet data was filtered (FILTERMODE record present)
    filter_mode: bool,
    /// Pivot tables (aggregated SX* records)
    pivot_tables: Vec<PivotTable>,
    pub(crate) source_pivot_table_count: usize,
    unreadable_pivot_cache_links: usize,
    /// Sheet protection state (PROTECT/OBJECTPROTECT/SCENPROTECT/PASSWORD)
    protection: SheetProtection,
    formatting: Arc<Formatting>,
    data_validation_settings: Option<DataValidationSettings>,
    data_validations: Vec<DataValidationRule>,
    row_layouts: BTreeMap<u16, Row>,
    column_layouts: Vec<Column>,
    layout: layout::Layout,
    worksheet_views: Vec<View>,
    page_setup: Option<PageSetup>,
    calculation: crate::calculation::WorksheetCalculation,
    scenario_manager: Option<crate::scenario::ScenarioManager>,
    vba_code_name: Option<String>,
    conditional_formattings: Vec<ConditionalFormatting>,
    conditional_formattings12: Vec<crate::conditional_format::ConditionalFormatting12>,
    conditional_format_extensions: Vec<crate::conditional_format::ConditionalExtension>,
    consolidation: Option<crate::consolidation::Consolidation>,
    formula_error_features: Vec<crate::formula_errors::FormulaErrorFeature>,
    formula_metadata_defects: Vec<crate::formula_metadata::Defect>,
    list_objects: Vec<crate::list_object::ListObject>,
    row_block_index: Result<Option<crate::row_block_index::RowBlockIndex>, String>,
    /// Sheet tab color and publish state (SHEETEXT record).
    sheet_ext: Option<crate::sheet_ext::SheetExt>,
    /// What-if data tables (TABLE records), in record order.
    data_tables: Vec<crate::data_table::DataTable>,
    /// Default phonetic format and visible phonetic ranges (PHONETICINFO).
    phonetic_info: Option<crate::phonetic_info::PhoneticInfo>,
    /// Query tables (QUERYTABLE sequences), in record order.
    query_tables: Vec<crate::query_table::QueryTable>,
    /// Custom views (UserSViewBegin…UserSViewEnd brackets), in record order.
    custom_views: Vec<crate::custom_view::SheetCustomView>,
    /// Web pages published from this sheet (`WebPub` records), in record order.
    web_publications: Vec<crate::web_pub::WebPub>,
}

impl Worksheet {
    /// Create a new worksheet
    #[must_use]
    pub fn new(name: String) -> Self {
        Worksheet {
            name,
            source_bound: false,
            cells: cell_map::CellMap::default(),
            array_formulas: Vec::new(),
            shared_formulas: Vec::new(),
            max_row: 0,
            max_col: 0,
            dimensions_declared: false,
            shared_strings: None,
            shared_string_properties: None,
            merged_cells: Vec::new(),
            hyperlinks: Vec::new(),
            comments: Vec::new(),
            autofilter: None,
            sort_info: None,
            sort_data: None,
            filter_mode: false,
            pivot_tables: Vec::new(),
            source_pivot_table_count: 0,
            unreadable_pivot_cache_links: 0,
            protection: SheetProtection::default(),
            formatting: Arc::new(Formatting::default()),
            data_validation_settings: None,
            data_validations: Vec::new(),
            row_layouts: BTreeMap::new(),
            column_layouts: Vec::new(),
            layout: layout::Layout::default(),
            worksheet_views: Vec::new(),
            page_setup: None,
            calculation: crate::calculation::WorksheetCalculation::default(),
            scenario_manager: None,
            vba_code_name: None,
            conditional_formattings: Vec::new(),
            conditional_formattings12: Vec::new(),
            conditional_format_extensions: Vec::new(),
            consolidation: None,
            formula_error_features: Vec::new(),
            formula_metadata_defects: Vec::new(),
            list_objects: Vec::new(),
            row_block_index: Ok(None),
            sheet_ext: None,
            data_tables: Vec::new(),
            phonetic_info: None,
            query_tables: Vec::new(),
            custom_views: Vec::new(),
            web_publications: Vec::new(),
        }
    }

    /// Create a new worksheet with shared strings (Arc for zero-copy sharing)
    #[must_use]
    pub fn with_shared_strings(name: String, shared_strings: Arc<Vec<String>>) -> Self {
        Worksheet {
            name,
            source_bound: false,
            cells: cell_map::CellMap::default(),
            array_formulas: Vec::new(),
            shared_formulas: Vec::new(),
            max_row: 0,
            max_col: 0,
            dimensions_declared: false,
            shared_strings: Some(shared_strings),
            shared_string_properties: None,
            merged_cells: Vec::new(),
            hyperlinks: Vec::new(),
            comments: Vec::new(),
            autofilter: None,
            sort_info: None,
            sort_data: None,
            filter_mode: false,
            pivot_tables: Vec::new(),
            source_pivot_table_count: 0,
            unreadable_pivot_cache_links: 0,
            protection: SheetProtection::default(),
            formatting: Arc::new(Formatting::default()),
            data_validation_settings: None,
            data_validations: Vec::new(),
            row_layouts: BTreeMap::new(),
            column_layouts: Vec::new(),
            layout: layout::Layout::default(),
            worksheet_views: Vec::new(),
            page_setup: None,
            calculation: crate::calculation::WorksheetCalculation::default(),
            scenario_manager: None,
            vba_code_name: None,
            conditional_formattings: Vec::new(),
            conditional_formattings12: Vec::new(),
            conditional_format_extensions: Vec::new(),
            consolidation: None,
            formula_error_features: Vec::new(),
            formula_metadata_defects: Vec::new(),
            list_objects: Vec::new(),
            row_block_index: Ok(None),
            sheet_ext: None,
            data_tables: Vec::new(),
            phonetic_info: None,
            query_tables: Vec::new(),
            custom_views: Vec::new(),
            web_publications: Vec::new(),
        }
    }

    /// Add a cell to an authored worksheet.
    ///
    /// Decoded worksheets are source-bound and reject this create-only edit
    /// because this crate has no whole-sheet BIFF8 save path for them.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add_cell(&mut self, cell: Cell) -> Result<()> {
        self.ensure_authored("add_cell")?;
        self.max_row = self.max_row.max(cell.row());
        self.max_col = self.max_col.max(cell.column());
        self.cells.insert(cell);
        Ok(())
    }

    /// Stores a decoded cell at `position` with one map lookup: `occupied`
    /// runs first when a cell is already there, and its error leaves the
    /// worksheet unchanged; `decode` then builds the cell that replaces it.
    pub(crate) fn insert_decoded_cell(
        &mut self,
        position: (u32, u32),
        occupied: impl FnOnce() -> Result<()>,
        decode: impl FnOnce() -> Cell,
    ) -> Result<()> {
        if self.source_bound {
            // As for `add_cell`, a duplicate is reported before the refusal.
            if self.cells.get(position).is_some() {
                occupied()?;
            }
            return Err(Error::SourceBoundWorksheetMutation {
                operation: "add_cell",
            });
        }
        self.cells.insert_with(position, occupied, decode)?;
        self.max_row = self.max_row.max(position.0);
        self.max_col = self.max_col.max(position.1);
        Ok(())
    }

    pub(crate) fn append_scalar(&mut self, record: &crate::records::CellRecord) -> bool {
        if self.source_bound || self.cells.len() < 2048 {
            return false;
        }
        let Some(strings) = &self.shared_strings else {
            return false;
        };
        let Some(value) = crate::cell::Scalar::from_record(record, &self.formatting) else {
            return false;
        };
        if !self.cells.append_scalar(value, strings) {
            return false;
        }
        let (row, col) = value.position();
        self.max_row = self.max_row.max(row);
        self.max_col = self.max_col.max(col);
        true
    }

    pub(crate) fn append_blank_range(
        &mut self,
        row: u16,
        first: u16,
        formats: &[[u8; 2]],
        cache: &mut BlankFormats,
    ) -> bool {
        if self.source_bound || !self.cells.append_blanks(row, first, formats, cache) {
            return false;
        }
        self.max_row = self.max_row.max(u32::from(row));
        self.max_col = self
            .max_col
            .max(u32::from(first) + formats.len() as u32 - 1);
        true
    }

    pub(crate) fn stored_cell_count(&self) -> usize {
        self.cells.len()
    }

    /// Set worksheet dimensions
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_dimensions(
        &mut self,
        _first_row: u32,
        last_row: u32,
        _first_col: u32,
        last_col: u32,
    ) -> Result<()> {
        self.ensure_authored("set_dimensions")?;
        self.dimensions_declared = true;
        // Adjust max_row and max_col based on dimensions
        self.max_row = self.max_row.max(last_row.saturating_sub(1));
        self.max_col = self.max_col.max(last_col.saturating_sub(1));
        Ok(())
    }

    /// Get shared strings reference
    #[must_use]
    pub fn shared_strings(&self) -> Option<&[String]> {
        self.shared_strings.as_ref().map(|arc| arc.as_slice())
    }

    pub(crate) fn with_shared_string_properties(
        name: String,
        shared_strings: Arc<Vec<String>>,
        shared_string_properties: Arc<Vec<Option<Box<crate::records::SharedStringProperties>>>>,
    ) -> Self {
        let mut worksheet = Self::with_shared_strings(name, shared_strings);
        worksheet.shared_string_properties = Some(shared_string_properties);
        worksheet
    }

    /// Whether this worksheet was decoded from an existing workbook.
    #[must_use]
    pub fn is_source_bound(&self) -> bool {
        self.source_bound
    }

    /// Whether the source declared a worksheet Dimensions record.
    #[must_use]
    pub fn has_declared_dimensions(&self) -> bool {
        self.dimensions_declared
    }

    pub(crate) fn mark_source_bound(&mut self) {
        self.source_bound = true;
    }

    fn ensure_authored(&self, operation: &'static str) -> Result<()> {
        if self.source_bound {
            Err(Error::SourceBoundWorksheetMutation { operation })
        } else {
            Ok(())
        }
    }

    /// Rich-text and phonetic metadata for a zero-based shared-string index.
    #[must_use]
    pub fn shared_string_properties(
        &self,
        index: u32,
    ) -> Option<&crate::records::SharedStringProperties> {
        self.shared_string_properties
            .as_ref()?
            .get(index as usize)?
            .as_deref()
    }

    /// Rich-text and phonetic metadata for a `LabelSst` cell.
    #[must_use]
    pub fn shared_string_properties_for_cell(
        &self,
        cell: &Cell,
    ) -> Option<&crate::records::SharedStringProperties> {
        self.shared_string_properties(cell.shared_string_index()?)
    }

    /// Every fact of this worksheet except its decoded cells and the
    /// workbook-shared formatting table, for tests that compare the complete
    /// reader with its validation-only mode.
    ///
    /// The cell map, and the extents it contributes to, are cleared; the
    /// formatting table is replaced because its lookup index is a hash map
    /// whose `Debug` order differs between two opens of the same bytes.
    #[cfg(test)]
    pub(crate) fn without_cells_for_tests(&self) -> Self {
        let mut facts = self.clone();
        facts.cells.clear();
        facts.max_row = 0;
        facts.max_col = 0;
        facts.formatting = Arc::new(Formatting::default());
        facts
    }

    /// Number of decoded cells, for tests.
    #[cfg(test)]
    pub(crate) fn cell_count_for_tests(&self) -> usize {
        self.cells.len()
    }

    /// Decoded cell positions in row-major order, for tests.
    #[cfg(test)]
    pub(crate) fn cell_positions_for_tests(&self) -> Vec<(u32, u32)> {
        self.cells.keys()
    }

    /// Borrow a stored cell at zero-based native BIFF coordinates.
    /// The shared [`WorksheetTrait::cell`] lookup instead uses one-based coordinates.
    #[must_use]
    #[inline]
    pub fn get_cell(&self, row: u32, col: u32) -> Option<&Cell> {
        self.cells.get((row, col))
    }

    /// Borrow stored cells in row-major order without collecting their references.
    ///
    /// Missing coordinates are omitted; formatting-only stored cells remain.
    pub fn stored_cells(&self) -> StoredCells<'_> {
        StoredCells {
            cells: self.cells.values(),
        }
    }

    /// Walk all stored positions in row-major order without expanding packed
    /// blanks. The positions and format indexes match [`Self::stored_cells`].
    pub fn stored_cell_views(&self) -> StoredCellViews<'_> {
        self.cells.views()
    }

    /// Visit the same positions and formats as [`Self::stored_cell_views`]
    /// without retaining decoded blocks. A borrowed cell is valid for the
    /// duration of its callback.
    ///
    /// # Errors
    ///
    /// Stops at the first error returned by `visit` and returns it unchanged.
    pub fn visit_stored_cells<E>(
        &self,
        visit: impl FnMut(StoredCellView<'_>) -> Result<(), E>,
    ) -> Result<(), E> {
        self.cells.visit(visit)
    }

    pub(crate) fn get_cell_mut(&mut self, row: u32, col: u32) -> Option<&mut Cell> {
        self.cells.get_mut((row, col))
    }

    /// Structurally valid BIFF8 Array owners in workbook record order.
    pub fn array_formulas(&self) -> impl ExactSizeIterator<Item = &ArrayFormula> {
        self.array_formulas.iter().map(Arc::as_ref)
    }

    /// Return the Array owner covering a zero-based worksheet coordinate.
    #[must_use]
    pub fn array_formula_at(&self, row: u32, col: u32) -> Option<&ArrayFormula> {
        self.get_cell(row, col)?.array_formula()
    }

    pub(crate) fn set_array_formulas(&mut self, owners: Vec<Arc<ArrayFormula>>) {
        self.array_formulas = owners;
    }

    /// Shared-formula templates, ordered by anchor cell.
    #[must_use]
    pub fn shared_formulas(&self) -> &[crate::shared_formula::SharedFormula] {
        &self.shared_formulas
    }

    /// The shared formula a cell's `PtgExp` names: the template anchored at
    /// `anchor`, or else the one whose range covers the zero-based cell.
    #[must_use]
    pub fn shared_formula(
        &self,
        row: u32,
        column: u32,
        anchor: (u16, u16),
    ) -> Option<&crate::shared_formula::SharedFormula> {
        self.shared_formulas
            .iter()
            .find(|shared| shared.anchor() == anchor)
            .or_else(|| {
                self.shared_formulas
                    .iter()
                    .find(|shared| shared.contains(row, column))
            })
    }

    pub(crate) fn set_shared_formulas(
        &mut self,
        shared: Vec<crate::shared_formula::SharedFormula>,
    ) {
        self.shared_formulas = shared;
    }

    // -- Merged cells --

    /// Add merged cell ranges parsed from a MERGECELLS record.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add_merged_cells(&mut self, ranges: &[MergedCellRange]) -> Result<()> {
        self.ensure_authored("add_merged_cells")?;
        self.merged_cells.extend_from_slice(ranges);
        Ok(())
    }

    /// All merged cell ranges in this worksheet.
    #[must_use]
    pub fn merged_cells(&self) -> &[MergedCellRange] {
        &self.merged_cells
    }

    // -- Hyperlinks --

    /// All hyperlinks in this worksheet.
    #[must_use]
    pub fn hyperlinks(&self) -> &[Hyperlink] {
        &self.hyperlinks
    }

    pub(crate) fn set_hyperlinks(&mut self, hyperlinks: Vec<Hyperlink>) {
        self.hyperlinks = hyperlinks;
    }

    // -- Comments --

    /// All comments/notes in this worksheet.
    #[must_use]
    pub fn comments(&self) -> &[Comment] {
        &self.comments
    }

    pub(crate) fn set_comments(&mut self, comments: Vec<Comment>) {
        self.comments = comments;
    }

    // -- AutoFilter --

    /// Initialize `AutoFilter` with the given column count (from AUTOFILTERINFO).
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_autofilter_info(&mut self, column_count: u16) -> Result<()> {
        self.ensure_authored("set_autofilter_info")?;
        self.autofilter = Some(AutoFilterInfo {
            column_count,
            columns: Vec::new(),
        });
        Ok(())
    }

    /// Add an `AutoFilter` column definition (from AUTOFILTER record).
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add_autofilter_column(&mut self, col: AutoFilterColumn) -> Result<()> {
        self.ensure_authored("add_autofilter_column")?;
        if let Some(ref mut af) = self.autofilter {
            af.columns.push(col);
        }
        Ok(())
    }

    /// `AutoFilter` configuration, if any.
    #[must_use]
    pub fn autofilter(&self) -> Option<&AutoFilterInfo> {
        self.autofilter.as_ref()
    }

    // -- Sort --

    /// Set the sort configuration (from SORT record).
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_sort_info(&mut self, info: SortInfo) -> Result<()> {
        self.ensure_authored("set_sort_info")?;
        self.sort_info = Some(info);
        Ok(())
    }

    /// Sort configuration, if any.
    #[must_use]
    pub fn sort_info(&self) -> Option<&SortInfo> {
        self.sort_info.as_ref()
    }

    /// Extended range sort metadata, including color, icon, and custom-list keys.
    #[must_use]
    pub fn sort(&self) -> Option<&Config> {
        self.sort_data.as_ref()
    }

    pub(crate) fn set_extended_sort(&mut self, sort_data: Config) {
        self.sort_data = Some(sort_data);
    }

    // -- Sheet extensions --

    /// Sheet tab color and publish state from the SHEETEXT record, when present.
    #[must_use]
    pub fn sheet_ext(&self) -> Option<&crate::sheet_ext::SheetExt> {
        self.sheet_ext.as_ref()
    }

    pub(crate) fn set_sheet_ext(&mut self, sheet_ext: crate::sheet_ext::SheetExt) {
        self.sheet_ext = Some(sheet_ext);
    }

    /// What-if data tables declared in this worksheet, in record order.
    #[must_use]
    pub fn data_tables(&self) -> &[crate::data_table::DataTable] {
        &self.data_tables
    }

    pub(crate) fn add_data_table(&mut self, table: crate::data_table::DataTable) {
        self.data_tables.push(table);
    }

    /// Default phonetic format and visible phonetic ranges, when present.
    #[must_use]
    pub fn phonetic_info(&self) -> Option<&crate::phonetic_info::PhoneticInfo> {
        self.phonetic_info.as_ref()
    }

    pub(crate) fn set_phonetic_info(&mut self, value: crate::phonetic_info::PhoneticInfo) {
        self.phonetic_info = Some(value);
    }

    /// Query tables of this worksheet (QUERYTABLE sequences), in record order.
    ///
    /// All connection strings, command text, URLs, and file paths are inert:
    /// stored verbatim and never opened, resolved, contacted, refreshed, or
    /// executed.
    #[must_use]
    pub fn query_tables(&self) -> &[crate::query_table::QueryTable] {
        &self.query_tables
    }

    pub(crate) fn set_query_tables(&mut self, query_tables: Vec<crate::query_table::QueryTable>) {
        self.query_tables = query_tables;
    }

    /// Custom views of this worksheet (UserSViewBegin…UserSViewEnd
    /// brackets), in record order. The records are inert: applying a view is
    /// a UI operation this reader never performs.
    #[must_use]
    pub fn custom_views(&self) -> &[crate::custom_view::SheetCustomView] {
        &self.custom_views
    }

    pub(crate) fn add_custom_view(&mut self, view: crate::custom_view::SheetCustomView) {
        self.custom_views.push(view);
    }

    /// Web pages published from this worksheet (`WebPub` records), in record
    /// order. The records are inert: destination URLs and paths are never
    /// opened, resolved, or fetched.
    #[must_use]
    pub fn web_publications(&self) -> &[crate::web_pub::WebPub] {
        &self.web_publications
    }

    pub(crate) fn add_web_publication(&mut self, publication: crate::web_pub::WebPub) {
        self.web_publications.push(publication);
    }

    // -- Filter mode --

    /// Whether the sheet data was filtered (FILTERMODE 0x009B present).
    ///
    /// When `true`, at least one `AutoFilter` drop-down has active criteria.
    #[must_use]
    pub fn is_filter_mode(&self) -> bool {
        self.filter_mode
    }

    pub(crate) fn set_filter_mode(&mut self, filter_mode: bool) {
        self.filter_mode = filter_mode;
    }

    // -- Pivot tables --

    /// Add a fully assembled pivot table.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add_pivot_table(&mut self, pt: PivotTable) -> Result<()> {
        self.ensure_authored("add_pivot_table")?;
        self.pivot_tables.push(pt);
        Ok(())
    }

    pub(crate) fn check_pivot_cache_links(
        &mut self,
        mut keep: impl FnMut(&PivotTable) -> Result<bool>,
    ) -> Result<()> {
        for table in std::mem::take(&mut self.pivot_tables) {
            if keep(&table)? {
                self.pivot_tables.push(table);
            } else {
                self.unreadable_pivot_cache_links += 1;
            }
        }
        Ok(())
    }

    /// Number of parsed views omitted because their own cache or link was unreadable.
    #[must_use]
    pub fn unreadable_pivot_cache_links(&self) -> usize {
        self.unreadable_pivot_cache_links
    }

    /// Number of SXVIEW headers read on this worksheet, including views the
    /// reader could not retain because their view records or cache were unreadable.
    #[must_use]
    pub fn source_pivot_table_count(&self) -> usize {
        self.source_pivot_table_count
    }

    /// All pivot tables in this worksheet.
    #[must_use]
    pub fn pivot_tables(&self) -> &[PivotTable] {
        &self.pivot_tables
    }

    /// Finds a `PivotTable` by its SXVIEW table name.
    #[must_use]
    pub fn pivot_table(&self, name: &str) -> Option<&PivotTable> {
        self.pivot_tables
            .iter()
            .find(|table| table.view.name == name)
    }

    /// Formula error-checking shared features declared for this worksheet.
    #[must_use]
    pub fn formula_error_features(&self) -> &[crate::formula_errors::FormulaErrorFeature] {
        &self.formula_error_features
    }

    pub(crate) fn set_formula_error_features(
        &mut self,
        features: Vec<crate::formula_errors::FormulaErrorFeature>,
    ) {
        self.formula_error_features = features;
    }

    /// Nonconforming Formula metadata preserved without evaluating or
    /// normalizing the source token stream.
    #[must_use]
    pub fn formula_metadata_defects(&self) -> &[crate::formula_metadata::Defect] {
        &self.formula_metadata_defects
    }

    pub(crate) fn set_formula_metadata_defects(
        &mut self,
        defects: Vec<crate::formula_metadata::Defect>,
    ) {
        self.formula_metadata_defects = defects;
    }

    /// Legacy BIFF8 worksheet tables in feature-record order.
    #[must_use]
    pub fn list_objects(&self) -> &[crate::list_object::ListObject] {
        &self.list_objects
    }

    pub(crate) fn set_list_objects(&mut self, tables: Vec<crate::list_object::ListObject>) {
        self.list_objects = tables;
    }

    /// Optional worksheet `INDEX`/`DBCELL` accelerator.
    ///
    /// Corrupt optional metadata is reported here without preventing cell parsing.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn row_block_index(&self) -> Result<Option<&crate::row_block_index::RowBlockIndex>, &str> {
        match &self.row_block_index {
            Ok(value) => Ok(value.as_ref()),
            Err(error) => Err(error.as_str()),
        }
    }

    pub(crate) fn set_row_block_index(
        &mut self,
        value: Result<Option<crate::row_block_index::RowBlockIndex>>,
    ) {
        self.row_block_index = value.map_err(|error| error.to_string());
    }

    // -- Sheet Protection --

    /// Get the sheet protection state.
    #[must_use]
    pub fn protection(&self) -> &SheetProtection {
        &self.protection
    }

    /// Get mutable protection state for an authored worksheet.
    ///
    /// Parsed protection metadata is source-bound because ordinary worksheet
    /// serialization is not available.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn protection_mut(&mut self) -> Result<&mut SheetProtection> {
        self.ensure_authored("protection_mut")?;
        Ok(&mut self.protection)
    }

    pub(crate) fn set_formatting(&mut self, formatting: Arc<Formatting>) {
        self.formatting = formatting;
    }

    #[must_use]
    pub fn formatting(&self) -> &Formatting {
        &self.formatting
    }

    /// Worksheet-level BIFF8 data-validation settings, when present.
    #[must_use]
    pub fn data_validation_settings(&self) -> Option<&DataValidationSettings> {
        self.data_validation_settings.as_ref()
    }

    /// Data-validation rules in worksheet record order.
    #[must_use]
    pub fn data_validations(&self) -> &[DataValidationRule] {
        &self.data_validations
    }

    pub(crate) fn set_data_validation_settings(&mut self, settings: DataValidationSettings) {
        self.data_validation_settings = Some(settings);
    }

    pub(crate) fn add_data_validation(&mut self, rule: DataValidationRule) {
        self.data_validations.push(rule);
    }

    /// Layout metadata for a zero-based row index.
    #[must_use]
    pub fn row_layout(&self, row: u16) -> Option<&Row> {
        self.row_layouts.get(&row)
    }

    /// Row layout metadata in ascending row order.
    #[must_use]
    pub fn row_layouts(&self) -> impl ExactSizeIterator<Item = &Row> {
        self.row_layouts.values()
    }

    /// Column layout ranges in BIFF record order.
    #[must_use]
    pub fn column_layouts(&self) -> &[Column] {
        &self.column_layouts
    }

    /// The first layout range containing a zero-based column index.
    #[must_use]
    pub fn column_layout(&self, column: u8) -> Option<&Column> {
        let column = u16::from(column);
        self.column_layouts
            .iter()
            .find(|layout| (layout.first_column()..=layout.last_column()).contains(&column))
    }

    pub(crate) fn set_layouts(&mut self, rows: BTreeMap<u16, Row>, columns: Vec<Column>) {
        self.row_layouts = rows;
        self.column_layouts = columns;
    }

    /// Default dimensions and outline workspace state for this worksheet.
    #[must_use]
    pub fn layout(&self) -> &layout::Layout {
        &self.layout
    }

    pub(crate) fn set_layout(&mut self, layout: layout::Layout) {
        self.layout = layout;
    }

    /// The first display window associated with this worksheet.
    #[must_use]
    pub fn worksheet_view(&self) -> Option<&View> {
        self.worksheet_views.first()
    }

    /// All display windows associated with this worksheet in record order.
    #[must_use]
    pub fn worksheet_views(&self) -> &[View] {
        &self.worksheet_views
    }

    /// Frozen pane split of the first worksheet window as
    /// `(frozen_columns, frozen_rows)`.
    ///
    /// Returns `None` when the window has no panes or when the panes are
    /// split (unfrozen); use [`View::pane`] for split geometry.
    #[must_use]
    pub fn frozen_panes(&self) -> Option<(u16, u16)> {
        let view = self.worksheet_views.first()?;
        if !view.has_frozen_panes() {
            return None;
        }
        let pane = view.pane()?;
        Some((pane.horizontal_split(), pane.vertical_split()))
    }

    pub(crate) fn set_worksheet_views(&mut self, views: Vec<View>) {
        self.worksheet_views = views;
    }

    /// Print and page setup for this worksheet.
    #[must_use]
    pub fn page_setup(&self) -> Option<&PageSetup> {
        self.page_setup.as_ref()
    }

    pub(crate) fn set_page_setup(&mut self, page_setup: Option<PageSetup>) {
        self.page_setup = page_setup;
    }

    #[must_use]
    pub fn calculation(&self) -> &crate::calculation::WorksheetCalculation {
        &self.calculation
    }

    pub(crate) fn set_calculation(
        &mut self,
        calculation: crate::calculation::WorksheetCalculation,
    ) {
        self.calculation = calculation;
    }

    #[must_use]
    pub fn scenario_manager(&self) -> Option<&crate::scenario::ScenarioManager> {
        self.scenario_manager.as_ref()
    }

    pub(crate) fn set_scenario_manager(
        &mut self,
        scenario_manager: Option<crate::scenario::ScenarioManager>,
    ) {
        self.scenario_manager = scenario_manager;
    }

    #[must_use]
    pub fn vba_code_name(&self) -> Option<&str> {
        self.vba_code_name.as_deref()
    }
    pub(crate) fn set_vba_code_name(&mut self, code_name: Option<String>) {
        self.vba_code_name = code_name;
    }

    /// Legacy conditional formatting groups in worksheet record order.
    #[must_use]
    pub fn conditional_formattings(&self) -> &[ConditionalFormatting] {
        &self.conditional_formattings
    }

    pub(crate) fn set_conditional_formattings(
        &mut self,
        conditional_formattings: Vec<ConditionalFormatting>,
    ) {
        self.conditional_formattings = conditional_formattings;
    }
    #[must_use]
    pub fn conditional_formattings12(
        &self,
    ) -> &[crate::conditional_format::ConditionalFormatting12] {
        &self.conditional_formattings12
    }
    #[must_use]
    pub fn conditional_format_extensions(
        &self,
    ) -> &[crate::conditional_format::ConditionalExtension] {
        &self.conditional_format_extensions
    }
    pub(crate) fn set_conditional_formattings12(
        &mut self,
        value: Vec<crate::conditional_format::ConditionalFormatting12>,
    ) {
        self.conditional_formattings12 = value;
    }
    pub(crate) fn set_conditional_format_extensions(
        &mut self,
        value: Vec<crate::conditional_format::ConditionalExtension>,
    ) {
        self.conditional_format_extensions = value;
    }

    /// Data-consolidation settings and inert source directory for this worksheet.
    #[must_use]
    pub fn consolidation(&self) -> Option<&crate::consolidation::Consolidation> {
        self.consolidation.as_ref()
    }

    pub(crate) fn set_consolidation(
        &mut self,
        consolidation: Option<crate::consolidation::Consolidation>,
    ) {
        self.consolidation = consolidation;
    }

    #[must_use]
    pub fn format_for_cell(&self, row: u32, col: u32) -> Option<&ExtendedFormat> {
        let cell = self.get_cell(row, col)?;
        self.formatting.cell_format(cell.xf_index())
    }

    #[must_use]
    pub fn number_format_for_cell(&self, row: u32, col: u32) -> Option<&NumberFormat> {
        let format = self.format_for_cell(row, col)?;
        self.formatting.number_format(format.number_format_id())
    }

    #[must_use]
    pub fn is_date_time_formatted(&self, row: u32, col: u32) -> bool {
        self.get_cell(row, col)
            .is_some_and(|cell| self.formatting.is_date_time_xf(cell.xf_index()))
    }
}

fn trait_cell_position(row: u32, column: u32) -> Result<(u32, u32)> {
    if !(1..=65_536).contains(&row) || !(1..=256).contains(&column) {
        return Err(Error::InvalidCellReference(format!(
            "({row}, {column}) is outside the one-based XLS grid"
        )));
    }
    Ok((row - 1, column - 1))
}

impl WorksheetTrait for Worksheet {
    /// Stored cells are borrowed; an absent position reads as an owned
    /// empty cell.
    type Error = Error;
    type Cell<'a> = Cow<'a, Cell>;
    type Cells<'a> = Cells<'a>;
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
        match self.cells.get((row, column)) {
            // Return reference instead of clone - zero-copy!
            Some(cell) => Ok(Cow::Borrowed(cell)),
            // Return empty cell for missing positions (owned, unavoidable)
            None => Ok(Cow::Owned(Cell::new(row, column, CellValue::Empty))),
        }
    }

    fn cell_by_coordinate(&self, coordinate: &str) -> Result<Cow<'_, Cell>> {
        let (row, col) = crate::utils::parse_cell_reference(coordinate)
            .ok_or_else(|| Error::InvalidCellReference(coordinate.to_string()))?;
        if row >= 65_536 || col >= 256 {
            return Err(Error::InvalidCellReference(coordinate.to_owned()));
        }
        self.cell(row + 1, col + 1)
    }

    fn cells(&self) -> Cells<'_> {
        Cells {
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
        let row_idx = crate::utils::truncate_usize_to_u32(row_idx);
        let mut row_data = Vec::new();

        for col in 0..=self.max_col {
            match self.cells.get((row_idx, col)) {
                Some(cell) => row_data.push(cell.value().clone()),
                None => row_data.push(CellValue::Empty),
            }
        }

        // Return owned data wrapped in Cow
        Ok(Cow::Owned(row_data))
    }

    fn cell_value(&self, row: u32, column: u32) -> Result<Cow<'_, CellValue>> {
        let (row, column) = trait_cell_position(row, column)?;
        match self.cells.get((row, column)) {
            Some(cell) => Ok(Cow::Borrowed(cell.value())),
            None => Ok(Cow::Borrowed(CellValue::EMPTY)),
        }
    }
}

/// The stored cells of an XLS worksheet in row-major order.
///
/// This named iterator keeps the worksheet's zero-copy cell walk concrete for
/// callers that need to retain it across an adapter state transition. The
/// cell map remains owned by the worksheet; no cell data is copied.
pub struct StoredCells<'a> {
    cells: cell_map::Values<'a>,
}

impl<'a> Iterator for StoredCells<'a> {
    type Item = &'a Cell;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        self.cells.next()
    }
}

/// The stored cells of an XLS worksheet, in row-major order: the iterator
/// [`Worksheet::cells`](WorksheetTrait::cells) returns.
pub struct Cells<'a> {
    cells: cell_map::Values<'a>,
}

impl<'a> Iterator for Cells<'a> {
    type Item = Result<Cow<'a, Cell>>;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        self.cells.next().map(|cell| Ok(Cow::Borrowed(cell)))
    }
}

/// The rows of an XLS worksheet: the iterator
/// [`Worksheet::rows`](WorksheetTrait::rows) returns.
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
