#![allow(
    clippy::wildcard_enum_match_arm,
    reason = "legacy module confines an intentional opaque or future-variant fallback to this codec boundary"
)]

//! Mutable XLSB worksheet state and CRUD model.

use crate::comments::Record;
use crate::conditional_formatting::Formatting;
use crate::hyperlinks::Hyperlink;
use crate::merged_cells::MergedCell;
use crate::package::data_validation::{Settings, Validation};
use crate::package::error::{Error, Result};
use crate::package::formula::{Compiler, Group, GroupKind, ParsedFormula, Parser, Range};
use crate::package::web_extension_bindings::Binding;
use litchi_core::sheet::CellValue;
use litchi_sheet::view::{Pane, Position, Selection, Split, State, View};
use litchi_sheet::{Cell, Rect};
use litchi_spreadsheet_drawing::vml::NoteBoxes;
use std::collections::{BTreeMap, HashSet};

use super::wire::{CellData, ColumnInfo, RowInfo, formula_requires_context_free_authoring};
use crate::page_setup::PageSetup;
use crate::sheet::settings::{HeaderFooter, HeaderFooterSettings};

const MAX_COLUMN_INDEX: u32 = 16_383;

/// Auto-filter configuration for a rectangular range.
///
/// The indices are 0-based and inclusive.
#[derive(Debug, Clone)]
pub(crate) struct AutoFilter {
    /// First row (0-based).
    pub row_first: u32,
    /// Last row (0-based, inclusive).
    pub row_last: u32,
    /// First column (0-based).
    pub col_first: u32,
    /// Last column (0-based, inclusive).
    pub col_last: u32,
}

/// Sheet protection options for XLSB.
///
/// This is a minimal representation used to drive the `BrtSheetProtection`
/// record. Individual flags are optional; when `None` the default from the
/// [MS-XLSB] examples / SheetJS writer is used.
#[derive(Debug, Clone, Default)]
pub struct SheetProtection {
    /// Optional password hash (Method 1). When `None`, no password is enforced.
    pub password_hash: Option<u16>,
    pub objects: Option<bool>,
    pub scenarios: Option<bool>,
    pub format_cells: Option<bool>,
    pub format_columns: Option<bool>,
    pub format_rows: Option<bool>,
    pub insert_columns: Option<bool>,
    pub insert_rows: Option<bool>,
    pub insert_hyperlinks: Option<bool>,
    pub delete_columns: Option<bool>,
    pub delete_rows: Option<bool>,
    pub select_locked_cells: Option<bool>,
    pub sort: Option<bool>,
    pub auto_filter: Option<bool>,
    pub pivot_tables: Option<bool>,
    pub select_unlocked_cells: Option<bool>,
}

/// Mutable XLSB worksheet supporting CRUD operations
#[derive(Debug, Clone)]
pub struct Worksheet {
    pub(crate) name: String,
    /// The sheet tab colour as RGB, when set.
    pub(crate) tab_color: Option<[u8; 3]>,
    pub(crate) cells: BTreeMap<(u32, u32), CellData>,
    pub(crate) max_row: u32,
    pub(crate) max_col: u32,
    pub(crate) merged_cells: Vec<MergedCell>,
    pub(crate) hyperlinks: Vec<Hyperlink>,
    pub(crate) comments: Vec<Record>,
    /// Column information (0-based column index).
    pub(crate) columns: BTreeMap<u32, ColumnInfo>,
    /// Row information (0-based row index).
    pub(crate) rows: BTreeMap<u32, RowInfo>,
    /// Optional auto-filter configuration.
    pub(crate) auto_filter: Option<AutoFilter>,
    /// Optional sheet protection configuration.
    pub(crate) sheet_protection: Option<SheetProtection>,
    /// Optional worksheet view configuration (zoom, pane, selections).
    pub(crate) view: Option<View>,
    /// Whether this is the active tab of the workbook that is being written.
    pub(crate) active: Option<bool>,
    /// Optional worksheet page and print settings.
    pub(crate) page_setup: Option<PageSetup>,
    pub(crate) first_page: Option<litchi_sheet::print::PageNumber>,
    pub(crate) header_footer: Option<HeaderFooter>,
    /// Data validation rules.
    pub(crate) data_validations: Vec<Validation>,
    pub(crate) validation_payloads: Vec<Vec<u8>>,
    pub(crate) data_validation_settings: Settings,
    pub(crate) data_validation14_settings: Settings,
    /// Conditional formatting rules.
    pub(crate) conditional_formattings: Vec<Formatting>,
    /// Inert Office Add-in range bindings.
    pub(crate) web_extension_bindings: Vec<Binding>,
    /// Optional sparkline block for a newly authored worksheet.
    pub(crate) sparkline_groups: Option<crate::sparkline::Groups>,
    /// Finite policy retained with `sparkline_groups` for final encoding.
    pub(crate) sparkline_limits: crate::sparkline::Limits,
    /// Array and shared formula definitions. Cell records contain only a
    /// `PtgExp` reference to one of these definitions.
    pub(crate) formula_groups: Vec<Group>,
    /// Original text for formula groups created through the text API. Binary
    /// groups intentionally have no entry and are never recompiled.
    pub(crate) formula_group_sources: BTreeMap<(u32, u32), String>,
    /// Structured tables (ListObjects) hosted on this sheet.
    pub(crate) tables: Vec<crate::package::table::Table>,
    /// XML column bindings keyed to structured table IDs on this sheet.
    pub(crate) mapped_tables: Vec<crate::xml_maps::MappedTable>,
    /// Singleton XML mappings stored in this sheet's tableSingleCells part.
    pub(crate) single_cell_mappings: Vec<crate::xml_maps::SingleCellBinding>,
    /// Losslessly preserved PivotTable definition parts hosted on this sheet.
    pub(crate) pivot_table_views: Vec<crate::pivot_view::Part>,
    /// Typed DrawingML charts anchored on this sheet.
    pub(crate) charts: Vec<crate::builder::chart::Chart>,
    /// Typed image parts anchored in the same Drawings part.
    pub(crate) images: Vec<crate::writer::Image>,
    /// Cached sum of encoded image bytes for constant-time safety checks.
    pub(crate) image_bytes: usize,
    /// Top-level DrawingML shapes and text boxes.
    pub(crate) shapes: Vec<crate::writer::ShapeSpec>,
    /// Top-level DrawingML shape groups.
    pub(crate) groups: Vec<crate::writer::GroupSpec>,
    /// Top-level DrawingML connection shapes.
    pub(crate) connections: Vec<crate::writer::ConnectionShapeSpec>,
    /// Relationship ID allocated for the sheet's Drawings part.
    pub(crate) drawing_rel_id: Option<String>,
    /// Boxes of notes that do not take the default place beside their cell.
    pub(crate) note_boxes: Option<std::sync::Arc<NoteBoxes>>,
    /// Relationship ID allocated for the VML drawing of the notes.
    pub(crate) legacy_drawing_rel_id: Option<String>,
    /// Relationship IDs allocated for `tables` by the workbook writer, in
    /// table order. Populated during `Builder::build`.
    pub(crate) table_rel_ids: Vec<String>,
}

/// Formatting and outline metadata for an authored column span.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct ColumnSpan {
    /// Width in character units; `None` uses the sheet default.
    pub width: Option<f64>,
    /// Whether the span is hidden.
    pub hidden: bool,
    /// Whether the width was inferred via best-fit.
    pub best_fit: bool,
    /// Outline level from 0 through 7.
    pub outline_level: u8,
    /// Whether the outline group is collapsed.
    pub collapsed: bool,
    /// Cell XF index applied to the span.
    pub style_id: u32,
}

impl Worksheet {
    /// Create a new empty worksheet
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    ///
    /// let sheet = Worksheet::new("Sheet1");
    /// ```
    pub fn new<S: Into<String>>(name: S) -> Self {
        Worksheet {
            name: name.into(),
            tab_color: None,
            cells: BTreeMap::new(),
            max_row: 0,
            max_col: 0,
            merged_cells: Vec::new(),
            hyperlinks: Vec::new(),
            comments: Vec::new(),
            columns: BTreeMap::new(),
            rows: BTreeMap::new(),
            auto_filter: None,
            sheet_protection: None,
            view: None,
            active: None,
            page_setup: None,
            first_page: None,
            header_footer: None,
            data_validations: Vec::new(),
            validation_payloads: Vec::new(),
            data_validation_settings: Settings::default(),
            data_validation14_settings: Settings::default(),
            conditional_formattings: Vec::new(),
            web_extension_bindings: Vec::new(),
            sparkline_groups: None,
            sparkline_limits: crate::sparkline::Limits::DEFAULT,
            formula_groups: Vec::new(),
            formula_group_sources: BTreeMap::new(),
            tables: Vec::new(),
            mapped_tables: Vec::new(),
            single_cell_mappings: Vec::new(),
            pivot_table_views: Vec::new(),
            charts: Vec::new(),
            images: Vec::new(),
            image_bytes: 0,
            shapes: Vec::new(),
            groups: Vec::new(),
            connections: Vec::new(),
            drawing_rel_id: None,
            note_boxes: None,
            legacy_drawing_rel_id: None,
            table_rel_ids: Vec::new(),
        }
    }

    /// Get the worksheet name
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Rename the worksheet
    pub fn set_name<S: Into<String>>(&mut self, name: S) {
        self.name = name.into();
    }

    /// Set typed worksheet page and print settings.
    pub fn set_page_setup(&mut self, setup: PageSetup) {
        self.page_setup = Some(setup);
    }

    /// Override the first page number or restore automatic numbering.
    pub fn set_first_page_number(&mut self, number: Option<litchi_sheet::print::PageNumber>) {
        self.first_page = number;
    }

    /// Remove worksheet page and print settings.
    pub fn clear_page_setup(&mut self) {
        self.page_setup = None;
        self.first_page = None;
    }

    /// Set the same header and footer on every page. Excel format codes
    /// are retained. Each string occupies at most 255 UTF-16 units.
    pub fn set_header_footer(&mut self, header: Option<&str>, footer: Option<&str>) -> Result<()> {
        self.set_header_footer_settings(&HeaderFooterSettings {
            odd_header: header,
            odd_footer: footer,
            ..Default::default()
        })
    }

    /// Replace all header and footer text and flags. An unassigned settings
    /// value removes the collection. Set the corresponding difference flags
    /// to print separate even-page or first-page text.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid text, including picture fields or a
    /// section exceeding 255 UTF-16 code units.
    pub fn set_header_footer_settings(
        &mut self,
        settings: &HeaderFooterSettings<'_>,
    ) -> Result<()> {
        self.header_footer = if *settings == HeaderFooterSettings::default() {
            None
        } else {
            Some(HeaderFooter::authored(settings)?)
        };
        Ok(())
    }

    /// Set a cell value
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// sheet.set_cell(0, 0, "Hello");
    /// sheet.set_cell(0, 1, 42.0);
    /// sheet.set_cell(1, 0, true);
    /// ```
    pub fn set_cell<V: Into<CellValue>>(&mut self, row: u32, col: u32, value: V) {
        self.set_cell_with_style(row, col, value, 0);
    }

    /// Set a cell value with style
    pub fn set_cell_with_style<V: Into<CellValue>>(
        &mut self,
        row: u32,
        col: u32,
        value: V,
        style: u32,
    ) {
        self.remove_formula_groups_containing(row, col);
        let cell_data = CellData {
            value: value.into(),
            style,
            formula_binary: None,
            formula_flags: 0,
        };

        self.cells.insert((row, col), cell_data);
        self.max_row = self.max_row.max(row);
        self.max_col = self.max_col.max(col);
    }

    /// Set a formula using an already encoded `ParsedFormula`.
    ///
    /// This is the lossless path for formulas containing tokens that the text
    /// compiler does not yet understand. `cached_value` determines which
    /// `BrtFmla*` record is emitted.
    pub fn set_cell_formula_binary(
        &mut self,
        row: u32,
        col: u32,
        cached_value: CellValue,
        formula: ParsedFormula,
        always_calculate: bool,
        style: u32,
    ) {
        self.remove_formula_groups_containing(row, col);
        let cell_data = CellData {
            value: CellValue::Formula {
                formula: String::new(),
                cached_value: Some(Box::new(cached_value)),
                is_array: false,
                array_range: None,
            },
            style,
            formula_binary: Some(formula),
            formula_flags: if always_calculate { 0x0002 } else { 0 },
        };
        self.cells.insert((row, col), cell_data);
        self.max_row = self.max_row.max(row);
        self.max_col = self.max_col.max(col);
    }

    /// Set an XLSB array formula over an inclusive, 0-based cell range.
    ///
    /// Existing values in the range are retained as cached formula results.
    /// Cells without values are marked for recalculation.
    pub fn set_array_formula(
        &mut self,
        row_first: u32,
        col_first: u32,
        row_last: u32,
        col_last: u32,
        formula: &str,
    ) -> Result<()> {
        let range = Range::new(row_first, row_last, col_first, col_last)?;
        let definition = match crate::package::formula::text::Compiler::compile_array(formula, None)
        {
            Ok(definition) => definition,
            Err(error) if formula_requires_context_free_authoring(&error) => {
                crate::package::formula::text::Compiler::compile("0")?
            },
            Err(Error::UnsupportedFeature(_) | Error::UnsupportedFunction(_)) => {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "set_array_formula",
                    "the formula uses a construct outside the XLSB writer vocabulary",
                ));
            },
            Err(error) => return Err(error),
        };
        let group = Group {
            kind: GroupKind::Array,
            range,
            formula: definition,
            always_calculate: true,
        };
        self.install_formula_group(group, Some(formula))?;
        self.formula_group_sources
            .insert(range.top_left(), formula.to_string());
        Ok(())
    }

    /// Set an XLSB shared formula over an inclusive, 0-based cell range.
    ///
    /// Relative references are encoded once relative to the top-left cell and
    /// are expanded for each cell when the workbook is read.
    pub fn set_shared_formula(
        &mut self,
        row_first: u32,
        col_first: u32,
        row_last: u32,
        col_last: u32,
        formula: &str,
    ) -> Result<()> {
        let range = Range::new(row_first, row_last, col_first, col_last)?;
        let definition = match crate::package::formula::text::Compiler::compile_shared(
            formula, row_first, col_first,
        ) {
            Ok(definition) => definition,
            Err(error) if formula_requires_context_free_authoring(&error) => {
                crate::package::formula::text::Compiler::compile_shared("0", row_first, col_first)?
            },
            Err(Error::UnsupportedFeature(_) | Error::UnsupportedFunction(_)) => {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "set_shared_formula",
                    "the formula uses a construct outside the XLSB writer vocabulary",
                ));
            },
            Err(error) => return Err(error),
        };
        let group = Group {
            kind: GroupKind::Shared,
            range,
            formula: definition,
            always_calculate: false,
        };
        self.install_formula_group(group, Some(formula))?;
        self.formula_group_sources
            .insert(range.top_left(), formula.to_string());
        Ok(())
    }

    /// Set an array or shared formula from an already encoded definition.
    ///
    /// This is the lossless path for grouped formulas containing tokens that
    /// the text compiler or converter does not understand. Existing values in
    /// the group range are retained as cached results.
    pub fn set_formula_group_binary(&mut self, group: Group) -> Result<()> {
        // Validate both the range and parsed-formula framing before mutating
        // the worksheet.
        let _ = group.to_record_data(crate::raw::Limits::DEFAULT)?;
        if group.formula.exp_cell()?.is_some() {
            return Err(Error::InvalidFormula(
                "array/shared formula definition cannot contain PtgExp",
            ));
        }
        self.install_formula_group(group, None)
    }

    fn install_formula_group(&mut self, group: Group, anchor_formula: Option<&str>) -> Result<()> {
        if let Some(index) = self
            .formula_groups
            .iter()
            .position(|existing| existing.range.top_left() == group.range.top_left())
        {
            let replaced = self.formula_groups.remove(index);
            self.formula_group_sources
                .remove(&replaced.range.top_left());
            if replaced.kind == GroupKind::Array {
                self.normalize_array_formula_ranges(&[replaced.range.to_a1()]);
            }
        }

        let range_text = group.range.to_a1();
        for row in group.range.row_first..=group.range.row_last {
            for col in group.range.col_first..=group.range.col_last {
                let cached_value = self
                    .cells
                    .get(&(row, col))
                    .and_then(|cell| match &cell.value {
                        CellValue::Empty => None,
                        CellValue::Formula { cached_value, .. } => cached_value.clone(),
                        value => Some(Box::new(value.clone())),
                    });
                let style = self.cells.get(&(row, col)).map_or(0, |cell| cell.style);
                let decoded = || -> Result<String> {
                    let tokens = match group.kind {
                        GroupKind::Array => Parser::with_extra(
                            &group.formula.rgce,
                            &group.formula.rgcb,
                            crate::raw::Limits::DEFAULT,
                        )
                        .parse()?,
                        GroupKind::Shared => Parser::with_base_cell_and_extra(
                            &group.formula.rgce,
                            &group.formula.rgcb,
                            row,
                            col,
                            crate::raw::Limits::DEFAULT,
                        )
                        .parse()?,
                    };
                    Ok(Compiler::try_tokens_to_string(&tokens)?)
                };
                let formula = match (group.kind, anchor_formula) {
                    (GroupKind::Array, Some(formula)) => formula.to_string(),
                    (GroupKind::Shared, _) => decoded().or_else(|error| {
                        if anchor_formula.is_none() {
                            Ok(String::new())
                        } else {
                            Err(error)
                        }
                    })?,
                    (GroupKind::Array, None) => decoded().unwrap_or_default(),
                };
                self.cells.insert(
                    (row, col),
                    CellData {
                        value: CellValue::Formula {
                            formula,
                            cached_value,
                            is_array: group.kind == GroupKind::Array,
                            array_range: (group.kind == GroupKind::Array)
                                .then(|| range_text.clone()),
                        },
                        style,
                        formula_binary: None,
                        formula_flags: 0,
                    },
                );
            }
        }
        self.max_row = self.max_row.max(group.range.row_last);
        self.max_col = self.max_col.max(group.range.col_last);
        self.formula_groups.push(group);
        Ok(())
    }

    fn remove_formula_groups_containing(&mut self, row: u32, col: u32) {
        let removed_anchors = self
            .formula_groups
            .iter()
            .filter(|group| group.range.contains(row, col))
            .map(|group| group.range.top_left())
            .collect::<Vec<_>>();
        let removed_array_ranges: Vec<String> = self
            .formula_groups
            .iter()
            .filter(|group| group.kind == GroupKind::Array && group.range.contains(row, col))
            .map(|group| group.range.to_a1())
            .collect();
        self.formula_groups
            .retain(|group| !group.range.contains(row, col));
        for anchor in removed_anchors {
            self.formula_group_sources.remove(&anchor);
        }
        if removed_array_ranges.is_empty() {
            return;
        }
        self.normalize_array_formula_ranges(&removed_array_ranges);
    }

    fn normalize_array_formula_ranges(&mut self, ranges: &[String]) {
        for cell in self.cells.values_mut() {
            if let CellValue::Formula {
                is_array,
                array_range,
                ..
            } = &mut cell.value
                && array_range
                    .as_ref()
                    .is_some_and(|range| ranges.contains(range))
            {
                *is_array = false;
                *array_range = None;
            }
        }
    }

    fn dissolve_formula_groups_for_structure_change(&mut self) {
        self.formula_groups.clear();
        self.formula_group_sources.clear();
        for cell in self.cells.values_mut() {
            if let CellValue::Formula {
                is_array,
                array_range,
                ..
            } = &mut cell.value
            {
                *is_array = false;
                *array_range = None;
            }
        }
    }

    /// Get a cell value
    pub fn get_cell(&self, row: u32, col: u32) -> Option<&CellValue> {
        self.cells.get(&(row, col)).map(|c| &c.value)
    }

    /// Delete a cell
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// sheet.set_cell(0, 0, "Hello");
    /// sheet.delete_cell(0, 0);
    /// assert!(sheet.get_cell(0, 0).is_none());
    /// ```
    pub fn delete_cell(&mut self, row: u32, col: u32) -> Option<CellValue> {
        self.remove_formula_groups_containing(row, col);
        self.cells.remove(&(row, col)).map(|c| c.value)
    }

    /// Clear all cells in the worksheet
    pub fn clear(&mut self) {
        self.cells.clear();
        self.max_row = 0;
        self.max_col = 0;
        self.merged_cells.clear();
        self.hyperlinks.clear();
        self.comments.clear();
        self.columns.clear();
        self.rows.clear();
        self.auto_filter = None;
        self.sheet_protection = None;
        self.data_validations.clear();
        self.validation_payloads.clear();
        self.data_validation_settings = Settings::default();
        self.data_validation14_settings = Settings::default();
        self.conditional_formattings.clear();
        self.charts.clear();
        self.images.clear();
        self.image_bytes = 0;
        self.shapes.clear();
        self.groups.clear();
        self.connections.clear();
        self.drawing_rel_id = None;
        self.note_boxes = None;
        self.legacy_drawing_rel_id = None;
        self.formula_groups.clear();
        self.formula_group_sources.clear();
    }

    /// Set a custom column width (in character units) for a 0-based column.
    ///
    /// This controls the `BrtColInfo` width field. The default width from the
    /// sheet format properties (`BrtSheetFormatPr`) is used when no explicit
    /// width is set.
    pub fn set_column_width(&mut self, col: u32, width: f64) {
        if col > MAX_COLUMN_INDEX {
            return;
        }
        let mut info = self.column_info_at(col);
        info.width = Some(width);
        info.last_column = col;
        self.set_column_info_span(col, col, info);
    }

    /// Set width and hidden state for an inclusive 0-based column span.
    ///
    /// A span replaces any overlapping authored spans. The single-column
    /// setters split a span first, so existing callers can override one
    /// column without changing its neighbours. A span starting beyond the
    /// XLSB grid is ignored; a last column beyond the grid is clipped.
    pub fn set_column_span(
        &mut self,
        first_column: u32,
        last_column: u32,
        width: Option<f64>,
        hidden: bool,
    ) {
        if first_column > last_column || first_column > MAX_COLUMN_INDEX {
            return;
        }
        let last_column = last_column.min(MAX_COLUMN_INDEX);
        self.set_column_info_span(
            first_column,
            last_column,
            ColumnInfo {
                last_column,
                width,
                hidden,
                best_fit: false,
                outline_level: 0,
                collapsed: false,
                style_id: 0,
            },
        );
    }

    /// Set all representable `BrtColInfo` metadata for an inclusive span.
    ///
    /// A span replaces overlapping authored spans and is clipped to the
    /// XLSB column grid. Single-column setters split spans before applying an
    /// override.
    pub fn set_column_span_with(&mut self, first_column: u32, last_column: u32, span: ColumnSpan) {
        if first_column > last_column || first_column > MAX_COLUMN_INDEX {
            return;
        }
        let last_column = last_column.min(MAX_COLUMN_INDEX);
        self.set_column_info_span(
            first_column,
            last_column,
            ColumnInfo {
                last_column,
                width: span.width,
                hidden: span.hidden,
                best_fit: span.best_fit,
                outline_level: span.outline_level.min(7),
                collapsed: span.collapsed,
                style_id: span.style_id,
            },
        );
    }

    /// Set whether a zero-based column is hidden.
    pub fn set_column_hidden(&mut self, col: u32, hidden: bool) {
        if col > MAX_COLUMN_INDEX {
            return;
        }
        let mut info = self.column_info_at(col);
        info.hidden = hidden;
        info.last_column = col;
        self.set_column_info_span(col, col, info);
    }

    /// Set whether a zero-based column width was automatically best-fit.
    pub fn set_column_best_fit(&mut self, col: u32, best_fit: bool) {
        if col > MAX_COLUMN_INDEX {
            return;
        }
        let mut info = self.column_info_at(col);
        info.best_fit = best_fit;
        info.last_column = col;
        self.set_column_info_span(col, col, info);
    }

    fn column_info_at(&self, col: u32) -> ColumnInfo {
        self.columns
            .range(..=col)
            .next_back()
            .filter(|(_, info)| info.last_column >= col)
            .map_or(
                ColumnInfo {
                    last_column: col,
                    width: None,
                    hidden: false,
                    best_fit: false,
                    outline_level: 0,
                    collapsed: false,
                    style_id: 0,
                },
                |(_, info)| info.clone(),
            )
    }

    fn set_column_info_span(&mut self, first_column: u32, last_column: u32, mut info: ColumnInfo) {
        self.split_column_at(first_column);
        if let Some(after) = last_column.checked_add(1) {
            self.split_column_at(after);
        }
        let keys: Vec<u32> = self
            .columns
            .range(first_column..=last_column)
            .map(|(&first, _)| first)
            .collect();
        for first in keys {
            self.columns.remove(&first);
        }
        info.last_column = last_column;
        self.columns.insert(first_column, info);
        self.merge_touched_column(first_column);
    }

    fn split_column_at(&mut self, column: u32) {
        let Some((&first, info)) = self.columns.range(..=column).next_back() else {
            return;
        };
        if first == column || info.last_column < column {
            return;
        }
        let mut left = info.clone();
        left.last_column = column - 1;
        let mut right = info.clone();
        right.last_column = info.last_column;
        self.columns.insert(first, left);
        self.columns.insert(column, right);
    }

    fn merge_touched_column(&mut self, first_column: u32) {
        let mut current_first = first_column;
        if let Some((&previous_first, previous)) = self.columns.range(..first_column).next_back()
            && self.columns.get(&first_column).is_some_and(|current| {
                previous.last_column.checked_add(1) == Some(first_column)
                    && previous.width == current.width
                    && previous.hidden == current.hidden
                    && previous.best_fit == current.best_fit
                    && previous.outline_level == current.outline_level
                    && previous.collapsed == current.collapsed
                    && previous.style_id == current.style_id
            })
        {
            let current_last = self
                .columns
                .get(&first_column)
                .map_or(first_column, |current| current.last_column);
            if let Some(previous) = self.columns.get_mut(&previous_first) {
                previous.last_column = current_last;
            }
            self.columns.remove(&first_column);
            current_first = previous_first;
        }
        let Some(current) = self.columns.get(&current_first).cloned() else {
            return;
        };
        let Some((&next_first, next)) = self
            .columns
            .range((
                std::ops::Bound::Excluded(current_first),
                std::ops::Bound::Unbounded,
            ))
            .next()
        else {
            return;
        };
        let next_last = next.last_column;
        if current.last_column.checked_add(1) == Some(next_first)
            && current.width == next.width
            && current.hidden == next.hidden
            && current.best_fit == next.best_fit
            && current.outline_level == next.outline_level
            && current.collapsed == next.collapsed
            && current.style_id == next.style_id
        {
            if let Some(current) = self.columns.get_mut(&current_first) {
                current.last_column = next_last;
            }
            self.columns.remove(&next_first);
        }
    }

    /// Set a custom row height (in points) for a 0-based row.
    ///
    /// Heights are encoded in twips (1/20 of a point) in the `BrtRowHdr`
    /// records. When no explicit height is set, Excel's default of 15 points
    /// (300 twips) is used.
    pub fn set_row_height(&mut self, row: u32, height: f64) {
        let entry = self.rows.entry(row).or_insert(RowInfo {
            height: None,
            hidden: false,
        });
        entry.height = Some(height);
    }

    /// Set whether a zero-based row is hidden.
    pub fn set_row_hidden(&mut self, row: u32, hidden: bool) {
        let entry = self.rows.entry(row).or_insert(RowInfo {
            height: None,
            hidden: false,
        });
        entry.hidden = hidden;
    }

    /// Configure a basic auto-filter range for the worksheet.
    ///
    /// The indices are 0-based and inclusive.
    pub fn set_auto_filter(
        &mut self,
        row_first: u32,
        row_last: u32,
        col_first: u32,
        col_last: u32,
    ) {
        self.auto_filter = Some(AutoFilter {
            row_first,
            row_last,
            col_first,
            col_last,
        });
    }

    /// Set sheet protection options. Passing `None` clears protection.
    pub fn set_sheet_protection(&mut self, protection: Option<SheetProtection>) {
        self.sheet_protection = protection;
    }

    /// Set the worksheet view (zoom scales, pane, selections, tab-selected flag).
    ///
    /// The view model is shared with XLSX worksheets; see
    /// [`litchi_sheet::view::View`].
    pub fn set_view(&mut self, view: View) {
        self.view = Some(view);
    }

    /// Current worksheet view, including any pane configured by
    /// [`Self::freeze_panes`].
    pub fn view(&self) -> Option<&View> {
        self.view.as_ref()
    }

    /// Freeze panes at the specified position.
    ///
    /// `freeze_rows` is the number of rows frozen from the top and
    /// `freeze_cols` the number of columns frozen from the left. The frozen
    /// pane uses the first scrolling cell as its selection anchor, mirroring
    /// the XLSX writer.
    pub fn freeze_panes(&mut self, freeze_rows: u32, freeze_cols: u32) -> Result<()> {
        if freeze_rows == 0 && freeze_cols == 0 {
            return Ok(());
        }

        let top_left = Cell::at(freeze_rows, freeze_cols).map_err(|_error| {
            Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "the worksheet view freeze position is outside the XLSB range",
            )
        })?;
        self.freeze_panes_at(freeze_rows, freeze_cols, top_left)
    }

    /// Freeze rows and columns and scroll the unfrozen pane to `top_left`.
    ///
    /// The selection starts at the first visible cell. The origin must be
    /// outside the frozen rows and columns.
    pub fn freeze_panes_at(
        &mut self,
        freeze_rows: u32,
        freeze_cols: u32,
        top_left: Cell,
    ) -> Result<()> {
        if (freeze_rows == 0 && freeze_cols == 0)
            || top_left.row().get() < freeze_rows
            || top_left.column().get() < freeze_cols
        {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "the scroll origin must lie in the unfrozen pane",
            ));
        }
        let position = match (freeze_cols > 0, freeze_rows > 0) {
            (true, true) => Position::BottomRight,
            (true, false) => Position::TopRight,
            (false, true) => Position::BottomLeft,
            (false, false) => unreachable!("zero freeze panes return early"),
        };
        let horizontal = (freeze_cols > 0)
            .then(|| Split::new(f64::from(freeze_cols)))
            .transpose()
            .map_err(|_error| {
                Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "build_xlsb",
                    "the worksheet view horizontal split is invalid",
                )
            })?;
        let vertical = (freeze_rows > 0)
            .then(|| Split::new(f64::from(freeze_rows)))
            .transpose()
            .map_err(|_error| {
                Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "build_xlsb",
                    "the worksheet view vertical split is invalid",
                )
            })?;
        let selection = Selection::new(position, top_left, 0, vec![Rect::single(top_left)])
            .map_err(|_error| {
                Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "build_xlsb",
                    "the worksheet view selection is invalid",
                )
            })?;

        let view = self.view.get_or_insert_with(View::default);
        view.pane = Some(Pane {
            position,
            state: State::Frozen,
            horizontal,
            vertical,
            top_left,
        });
        view.selections = vec![selection];
        Ok(())
    }

    /// Remove freeze panes.
    pub fn unfreeze_panes(&mut self) {
        if let Some(view) = &mut self.view {
            view.pane = None;
            view.selections.clear();
        }
    }

    /// Add a merged cell range
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    /// use litchi_xlsb::merged_cells::MergedCell;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// sheet.add_merged_cell(MergedCell::new(0, 1, 0, 1)); // Merge A1:B2
    /// ```
    pub fn add_merged_cell(&mut self, merged: MergedCell) {
        self.merged_cells.push(merged);
    }

    /// Add a hyperlink
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    /// use litchi_xlsb::hyperlinks::Hyperlink;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// let link = Hyperlink::new(0, 0, 0, 0, "rId1".to_string())
    ///     .with_tooltip("Visit website".to_string());
    /// sheet.add_hyperlink(link);
    /// ```
    pub fn add_hyperlink(&mut self, hyperlink: Hyperlink) {
        self.hyperlinks.push(hyperlink);
    }

    /// Add a comment
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    /// use litchi_xlsb::comments::Record;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// let comment = Record::new(0, 0, "John".to_string(), "Important note".to_string());
    /// sheet.add_comment(comment);
    /// ```
    pub fn add_comment(&mut self, comment: Record) {
        self.comments.push(comment);
    }

    /// Place the boxes of the sheet's notes. A note without a place gets
    /// Excel's default box.
    pub fn set_note_boxes(&mut self, boxes: std::sync::Arc<NoteBoxes>) {
        self.note_boxes = Some(boxes);
    }

    /// Get all merged cells
    pub fn merged_cells(&self) -> &[MergedCell] {
        &self.merged_cells
    }

    /// Get all hyperlinks
    pub fn hyperlinks(&self) -> &[Hyperlink] {
        &self.hyperlinks
    }

    /// Get mutable access to all hyperlinks.
    ///
    /// This is primarily used by the workbook writer to inject concrete
    /// relationship IDs (`rId`) after creating external OPC relationships
    /// but before serializing `BrtHLink` records.
    pub(crate) fn hyperlinks_mut(&mut self) -> &mut [Hyperlink] {
        &mut self.hyperlinks
    }

    /// Get all comments
    /// Add a structured table (ListObject) hosted on this sheet.
    ///
    /// The table part is serialized and related from this worksheet when the
    /// workbook is saved. The display name is required by Excel; the column
    /// list, when present, must match the range width.
    pub fn add_table(&mut self, table: crate::package::table::Table) -> Result<()> {
        const MAX_TABLES_PER_SHEET: usize = 4_096;
        if self.tables.len() >= MAX_TABLES_PER_SHEET {
            return Err(Error::InvalidFormula(
                "worksheet table count exceeds the safety limit",
            ));
        }
        if table.display_name.as_deref().is_none_or(str::is_empty) {
            return Err(Error::InvalidFormula(
                "structured table requires a display name",
            ));
        }
        let range = &table.range;
        if range.first_row > range.last_row || range.first_column > range.last_column {
            return Err(Error::InvalidFormula("structured table range is inverted"));
        }
        let width = u64::from(range.last_column) - u64::from(range.first_column) + 1;
        if !table.columns.is_empty() && table.columns.len() as u64 != width {
            return Err(Error::InvalidFormula(
                "structured table declares columns for a range wide",
            ));
        }
        if self.tables.iter().any(|existing| existing.id == table.id) {
            return Err(Error::InvalidFormula("duplicate structured table id"));
        }
        self.tables.push(table);
        Ok(())
    }

    /// The structured tables hosted on this sheet.
    pub fn tables(&self) -> &[crate::package::table::Table] {
        &self.tables
    }

    /// Add or replace XML column bindings for a structured table ID.
    ///
    /// The table and catalog dependencies are checked during save. This local
    /// mutation first proves that the binding has a canonical bounded encoding.
    pub fn set_mapped_table(&mut self, mapping: crate::xml_maps::MappedTable) -> Result<&mut Self> {
        crate::xml_maps::serialize_table_bindings(&mapping, crate::xml_maps::Limits::DEFAULT)?;
        if self
            .single_cell_mappings
            .iter()
            .any(|existing| existing.table_id() == mapping.table_id())
        {
            return Err(Error::InvalidFormula(
                "XML list ID is already used by a single-cell mapping",
            ));
        }
        if let Some(index) = self
            .mapped_tables
            .iter()
            .position(|existing| existing.table_id() == mapping.table_id())
        {
            self.mapped_tables[index] = mapping;
        } else {
            self.mapped_tables.push(mapping);
        }
        Ok(self)
    }

    /// XML table bindings in stable insertion order.
    pub fn mapped_tables(&self) -> &[crate::xml_maps::MappedTable] {
        &self.mapped_tables
    }

    /// Remove XML bindings for one structured table ID.
    pub fn remove_mapped_table(&mut self, table_id: u32) -> Option<crate::xml_maps::MappedTable> {
        self.mapped_tables
            .iter()
            .position(|mapping| mapping.table_id() == table_id)
            .map(|index| self.mapped_tables.remove(index))
    }

    /// Clear every structured-table XML binding.
    pub fn clear_mapped_tables(&mut self) -> bool {
        let changed = !self.mapped_tables.is_empty();
        self.mapped_tables.clear();
        changed
    }

    /// Add or replace one singleton XML mapping by its workbook list ID.
    pub fn set_single_cell_mapping(
        &mut self,
        mapping: crate::xml_maps::SingleCellBinding,
    ) -> Result<&mut Self> {
        crate::xml_maps::serialize_single_cells(
            std::slice::from_ref(&mapping),
            crate::xml_maps::Limits::DEFAULT,
        )?;
        let cell = mapping.cell();
        if self
            .mapped_tables
            .iter()
            .any(|existing| existing.table_id() == mapping.table_id())
        {
            return Err(Error::InvalidFormula(
                "XML list ID is already used by a mapped table",
            ));
        }
        if let Some(index) = self
            .single_cell_mappings
            .iter()
            .position(|existing| existing.table_id() == mapping.table_id())
        {
            self.single_cell_mappings[index] = mapping;
        } else {
            self.single_cell_mappings.push(mapping);
        }
        self.max_row = self.max_row.max(cell.row());
        self.max_col = self.max_col.max(cell.column());
        Ok(self)
    }

    /// Singleton XML mappings in stable insertion order.
    pub fn single_cell_mappings(&self) -> &[crate::xml_maps::SingleCellBinding] {
        &self.single_cell_mappings
    }

    pub(crate) fn xml_mapping_overlaps_auto_filter(&self, row: u32, column: u32) -> bool {
        self.auto_filter.as_ref().is_some_and(|filter| {
            row >= filter.row_first
                && row <= filter.row_last
                && column >= filter.col_first
                && column <= filter.col_last
        })
    }

    pub(crate) fn xml_table_overlaps_auto_filter(
        &self,
        range: &crate::package::table::Range,
    ) -> bool {
        self.auto_filter.as_ref().is_some_and(|filter| {
            range.first_row <= filter.row_last
                && range.last_row >= filter.row_first
                && range.first_column <= filter.col_last
                && range.last_column >= filter.col_first
        })
    }

    /// Remove one singleton XML mapping by its workbook list ID.
    pub fn remove_single_cell_mapping(
        &mut self,
        table_id: u32,
    ) -> Option<crate::xml_maps::SingleCellBinding> {
        self.single_cell_mappings
            .iter()
            .position(|mapping| mapping.table_id() == table_id)
            .map(|index| self.single_cell_mappings.remove(index))
    }

    /// Clear every singleton XML mapping.
    pub fn clear_single_cell_mappings(&mut self) -> bool {
        let changed = !self.single_cell_mappings.is_empty();
        self.single_cell_mappings.clear();
        changed
    }

    /// Attach a losslessly preserved PivotTable definition part to this sheet.
    ///
    /// Its cache identifier is resolved against workbook PivotCaches at save
    /// time. Duplicate view names on one sheet are rejected immediately.
    pub fn add_pivot_table_view(&mut self, view: crate::pivot_view::Part) -> Result<()> {
        if self.pivot_table_views.len() >= 4_096 {
            return Err(Error::InvalidFormula(
                "worksheet PivotTable count exceeds the safety limit",
            ));
        }
        if self
            .pivot_table_views
            .iter()
            .any(|existing| crate::package::formula::excel_name_eq(existing.name(), view.name()))
        {
            return Err(Error::InvalidFormula(
                "duplicate PivotTable view name on worksheet",
            ));
        }
        self.pivot_table_views.push(view);
        Ok(())
    }

    /// Losslessly preserved PivotTable definition parts hosted on this sheet.
    pub fn pivot_table_views(&self) -> &[crate::pivot_view::Part] {
        &self.pivot_table_views
    }

    pub(crate) fn has_drawing_objects(&self) -> bool {
        !self.charts.is_empty()
            || !self.images.is_empty()
            || !self.shapes.is_empty()
            || !self.groups.is_empty()
            || !self.connections.is_empty()
    }

    fn clear_drawing_rel_id_if_empty(&mut self) {
        if !self.has_drawing_objects() {
            self.drawing_rel_id = None;
        }
    }

    /// Add a typed DrawingML chart anchored on this worksheet.
    ///
    /// XLSB uses the same chart and SpreadsheetDrawing XML as XLSX. The
    /// workbook writer emits the chart and drawing parts and stores their
    /// relationship in the binary `BrtDrawing` record. Pivot charts are
    /// resolved against PivotTable views attached to this workbook at save
    /// time.
    pub fn add_chart(&mut self, chart: crate::builder::chart::Chart) -> Result<()> {
        if self.charts.len() >= crate::package::drawing_write::MAX_CHARTS_PER_SHEET {
            return Err(Error::InvalidFormula(
                "worksheet chart count exceeds the safety limit",
            ));
        }
        crate::package::drawing_write::validate_chart(&chart)?;
        self.charts.push(chart);
        Ok(())
    }

    /// Typed DrawingML charts in drawing order.
    pub fn charts(&self) -> &[crate::builder::chart::Chart] {
        &self.charts
    }

    /// Remove one chart by drawing order.
    pub fn remove_chart(&mut self, index: usize) -> Result<crate::builder::chart::Chart> {
        if index >= self.charts.len() {
            return Err(Error::InvalidFormula(
                "chart index is out of bounds for charts",
            ));
        }
        let removed = self.charts.remove(index);
        self.clear_drawing_rel_id_if_empty();
        Ok(removed)
    }

    /// Remove every authored chart from this worksheet.
    pub fn clear_charts(&mut self) {
        self.charts.clear();
        self.clear_drawing_rel_id_if_empty();
    }

    /// Add a typed embedded image to this worksheet's Drawings part.
    pub fn add_image(&mut self, image: crate::writer::Image) -> Result<()> {
        if self.images.len() >= crate::package::drawing_image::MAX_XLSB_WORKSHEET_IMAGES {
            return Err(Error::InvalidFormula(
                "worksheet image count exceeds the safety limit",
            ));
        }
        image.validate()?;
        let total_bytes =
            self.image_bytes
                .checked_add(image.data().len())
                .ok_or(Error::InvalidLength {
                    expected: crate::package::drawing_image::MAX_XLSB_WORKSHEET_IMAGE_TOTAL_BYTES,
                    found: usize::MAX,
                })?;
        if total_bytes > crate::package::drawing_image::MAX_XLSB_WORKSHEET_IMAGE_TOTAL_BYTES {
            return Err(Error::InvalidLength {
                expected: crate::package::drawing_image::MAX_XLSB_WORKSHEET_IMAGE_TOTAL_BYTES,
                found: total_bytes,
            });
        }
        self.image_bytes = total_bytes;
        self.images.push(image);
        Ok(())
    }

    /// Typed embedded images in drawing order.
    pub fn images(&self) -> &[crate::writer::Image] {
        &self.images
    }

    /// Remove one embedded image by drawing order.
    pub fn remove_image(&mut self, index: usize) -> Result<crate::writer::Image> {
        if index >= self.images.len() {
            return Err(Error::InvalidFormula(
                "image index is out of bounds for images",
            ));
        }
        let removed = self.images.remove(index);
        self.image_bytes -= removed.data().len();
        self.clear_drawing_rel_id_if_empty();
        Ok(removed)
    }

    /// Remove every authored image from this worksheet.
    pub fn clear_images(&mut self) {
        self.images.clear();
        self.image_bytes = 0;
        self.clear_drawing_rel_id_if_empty();
    }

    fn drawing_shape_count(&self) -> usize {
        self.shapes.len() + self.groups.len() + self.connections.len()
    }

    /// Add a standard DrawingML shape or text box.
    pub fn add_shape(&mut self, shape: crate::writer::ShapeSpec) -> Result<()> {
        shape.validate(self.drawing_shape_count())?;
        self.shapes.push(shape);
        Ok(())
    }

    /// Add a plain-text DrawingML text box.
    pub fn add_text_box(
        &mut self,
        name: impl Into<String>,
        anchor: crate::shapes::Anchor,
        preset: crate::shapes::Preset,
        text: &str,
    ) -> Result<()> {
        self.add_shape(crate::writer::ShapeSpec::text_box(
            name, anchor, preset, text,
        ))
    }

    /// Authored top-level shapes in drawing order.
    pub fn shapes(&self) -> &[crate::writer::ShapeSpec] {
        &self.shapes
    }

    /// Remove one top-level shape.
    pub fn remove_shape(&mut self, index: usize) -> Result<crate::writer::ShapeSpec> {
        if index >= self.shapes.len() {
            return Err(Error::InvalidFormula(
                "shape index is out of bounds for shapes",
            ));
        }
        let removed = self.shapes.remove(index);
        self.clear_drawing_rel_id_if_empty();
        Ok(removed)
    }

    /// Add a nested DrawingML shape group.
    pub fn add_group(&mut self, group: crate::writer::GroupSpec) -> Result<()> {
        group.validate(self.drawing_shape_count())?;
        self.groups.push(group);
        Ok(())
    }

    /// Authored top-level shape groups in drawing order.
    pub fn groups(&self) -> &[crate::writer::GroupSpec] {
        &self.groups
    }

    /// Remove one top-level shape group.
    pub fn remove_group(&mut self, index: usize) -> Result<crate::writer::GroupSpec> {
        if index >= self.groups.len() {
            return Err(Error::InvalidFormula(
                "group index is out of bounds for groups",
            ));
        }
        let removed = self.groups.remove(index);
        self.clear_drawing_rel_id_if_empty();
        Ok(removed)
    }

    /// Add a DrawingML connection shape.
    pub fn add_connection(&mut self, connection: crate::writer::ConnectionShapeSpec) -> Result<()> {
        connection.validate(self.drawing_shape_count())?;
        self.connections.push(connection);
        Ok(())
    }

    /// Authored top-level connection shapes in drawing order.
    pub fn connections(&self) -> &[crate::writer::ConnectionShapeSpec] {
        &self.connections
    }

    /// Remove one top-level connection shape.
    pub fn remove_connection(
        &mut self,
        index: usize,
    ) -> Result<crate::writer::ConnectionShapeSpec> {
        if index >= self.connections.len() {
            return Err(Error::InvalidFormula(
                "connection index is out of bounds for connection shapes",
            ));
        }
        let removed = self.connections.remove(index);
        self.clear_drawing_rel_id_if_empty();
        Ok(removed)
    }

    /// Remove every authored shape, group, and connection shape.
    pub fn clear_drawing_shapes(&mut self) {
        self.shapes.clear();
        self.groups.clear();
        self.connections.clear();
        self.clear_drawing_rel_id_if_empty();
    }

    pub(crate) fn set_drawing_rel_id(&mut self, rel_id: Option<String>) {
        self.drawing_rel_id = rel_id;
    }

    pub fn comments(&self) -> &[Record] {
        &self.comments
    }

    /// Add a data validation rule.
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    /// use litchi_xlsb::package::data_validation::Validation;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// let mut dv = Validation::new(3, "A1:A10".to_string()); // list
    /// dv.formula1 = Some("Yes,No".to_string());
    /// sheet.add_data_validation(dv);
    /// ```
    pub fn add_data_validation(&mut self, dv: Validation) {
        self.validation_payloads.clear();
        self.data_validations.push(dv);
    }

    /// Validate and stage one classic validation with compiled operands or
    /// an inline list. On failure the worksheet retains its previous rules.
    pub fn try_add_compiled_validation(&mut self, rule: Validation) -> Result<()> {
        if self.data_validations.len() >= 65_534 {
            return Err(Error::InvalidFormula(
                "validation collection exceeds 65,534 rules",
            ));
        }
        let payload = crate::writer::data_validation::prepare_classic(&rule)?;
        if self.data_validations.len() == self.validation_payloads.len() {
            self.validation_payloads.push(payload);
        }
        self.data_validations.push(rule);
        Ok(())
    }

    /// Get all data validations.
    pub fn data_validations(&self) -> &[Validation] {
        &self.data_validations
    }

    /// Set UI prompt settings for classic `BrtDVal` rules.
    pub fn set_data_validation_settings(&mut self, settings: Settings) {
        self.data_validation_settings = settings;
    }

    /// Set UI prompt settings for Office 2013 `BrtDVal14` rules.
    pub fn set_data_validation14_settings(&mut self, settings: Settings) {
        self.data_validation14_settings = settings;
    }

    /// Add a conditional formatting block.
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    /// use crate::conditional_formatting::{
    ///     Formatting, Rule, RuleType,
    /// };
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// let mut cf = Formatting::new(vec!["A1:A10".to_string()]);
    /// let rule = Rule::new(RuleType::CellIs, 1);
    /// cf.add_rule(rule);
    /// sheet.add_conditional_formatting(cf);
    /// ```
    pub fn add_conditional_formatting(&mut self, cf: Formatting) {
        self.conditional_formattings.push(cf);
    }

    /// Get all conditional formatting blocks.
    pub fn conditional_formattings(&self) -> &[Formatting] {
        &self.conditional_formattings
    }

    /// Replace worksheet Office Add-in bindings after validating their payloads
    /// and unique application references.
    pub fn set_web_extension_bindings(&mut self, bindings: Vec<Binding>) -> Result<()> {
        let mut app_refs = HashSet::with_capacity(bindings.len());
        for binding in &bindings {
            binding.to_payload(crate::raw::Limits::DEFAULT)?;
            if !app_refs.insert(binding.application_reference.as_str()) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "build_xlsb",
                    "web-extension application references must be unique",
                ));
            }
        }
        if bindings.len() > 65_536 {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "the web-extension binding count exceeds the XLSB range",
            ));
        }
        self.web_extension_bindings = bindings;
        Ok(())
    }

    /// Office Add-in bindings that will be written to this worksheet.
    pub fn web_extension_bindings(&self) -> &[Binding] {
        &self.web_extension_bindings
    }

    /// The complete sparkline collection scheduled for this worksheet.
    pub fn sparkline_groups(&self) -> Option<&crate::sparkline::Groups> {
        self.sparkline_groups.as_ref()
    }

    /// Replace the complete sparkline collection using safe default limits.
    ///
    /// Formula tokens are structurally checked here and are proved against the
    /// finalized workbook name/XTI context before any worksheet is serialized.
    pub fn set_sparkline_groups(&mut self, groups: crate::sparkline::Groups) -> Result<&mut Self> {
        self.set_sparkline_groups_bounded(groups, crate::sparkline::Limits::DEFAULT)
    }

    /// Replace the complete sparkline collection under an explicit policy.
    ///
    /// Validation is completed before either the collection or its policy is
    /// published, so every failure leaves the worksheet unchanged.
    pub(crate) fn set_sparkline_groups_bounded(
        &mut self,
        groups: crate::sparkline::Groups,
        limits: crate::sparkline::Limits,
    ) -> Result<&mut Self> {
        groups
            .validate(limits)
            .map_err(|_error| Error::InvalidFormula("invalid authored sparkline groups"))?;
        self.sparkline_groups = Some(groups);
        self.sparkline_limits = limits;
        Ok(self)
    }

    /// Remove the complete authored sparkline collection.
    pub fn clear_sparkline_groups(&mut self) -> bool {
        let removed = self.sparkline_groups.take().is_some();
        self.sparkline_limits = crate::sparkline::Limits::DEFAULT;
        removed
    }

    /// Get the number of non-empty cells
    pub fn cell_count(&self) -> usize {
        self.cells.len()
    }

    /// Get dimensions (min_row, min_col, max_row, max_col)
    pub fn dimensions(&self) -> Option<(u32, u32, u32, u32)> {
        if self.cells.is_empty() {
            None
        } else {
            Some((0, 0, self.max_row, self.max_col))
        }
    }

    /// Delete a row (shifts remaining rows up)
    ///
    /// # Example
    ///
    /// ```ignore
    /// use litchi_xlsb::builder::Worksheet;
    ///
    /// let mut sheet = Worksheet::new("Sheet1");
    /// sheet.set_cell(0, 0, "Row 0");
    /// sheet.set_cell(1, 0, "Row 1");
    /// sheet.set_cell(2, 0, "Row 2");
    ///
    /// sheet.delete_row(1);
    ///
    /// // Row 2 becomes row 1
    /// assert_eq!(sheet.get_cell(1, 0).and_then(|v| v.as_str()), Some("Row 2"));
    /// ```
    pub fn delete_row(&mut self, row: u32) {
        self.dissolve_formula_groups_for_structure_change();
        // Remove all cells in the row
        self.cells.retain(|(r, _), _| *r != row);

        // Shift rows after the deleted row up
        let cells_to_move: Vec<_> = self
            .cells
            .iter()
            .filter(|((r, _), _)| *r > row)
            .map(|((r, c), cell)| (*r, *c, cell.clone()))
            .collect();

        for (r, c, cell) in cells_to_move {
            self.cells.remove(&(r, c));
            self.cells.insert((r - 1, c), cell);
        }

        // Recalculate max_row
        self.max_row = self.cells.keys().map(|(r, _)| *r).max().unwrap_or(0);
    }

    /// Delete a column (shifts remaining columns left)
    pub fn delete_column(&mut self, col: u32) {
        self.dissolve_formula_groups_for_structure_change();
        // Remove all cells in the column
        self.cells.retain(|(_, c), _| *c != col);

        // Shift columns after the deleted column left
        let cells_to_move: Vec<_> = self
            .cells
            .iter()
            .filter(|((_, c), _)| *c > col)
            .map(|((r, c), cell)| (*r, *c, cell.clone()))
            .collect();

        for (r, c, cell) in cells_to_move {
            self.cells.remove(&(r, c));
            self.cells.insert((r, c - 1), cell);
        }

        // Recalculate max_col
        self.max_col = self.cells.keys().map(|(_, c)| *c).max().unwrap_or(0);
    }

    /// Insert a row (shifts existing rows down)
    pub fn insert_row(&mut self, row: u32) {
        self.dissolve_formula_groups_for_structure_change();
        // Shift rows at and after the insert position down
        let cells_to_move: Vec<_> = self
            .cells
            .iter()
            .filter(|((r, _), _)| *r >= row)
            .map(|((r, c), cell)| (*r, *c, cell.clone()))
            .collect();

        for (r, c, cell) in cells_to_move {
            self.cells.remove(&(r, c));
            self.cells.insert((r + 1, c), cell);
        }

        // Recalculate max_row
        self.max_row = self.cells.keys().map(|(r, _)| *r).max().unwrap_or(0);
    }

    /// Insert a column (shifts existing columns right)
    pub fn insert_column(&mut self, col: u32) {
        self.dissolve_formula_groups_for_structure_change();
        // Shift columns at and after the insert position right
        let cells_to_move: Vec<_> = self
            .cells
            .iter()
            .filter(|((_, c), _)| *c >= col)
            .map(|((r, c), cell)| (*r, *c, cell.clone()))
            .collect();

        for (r, c, cell) in cells_to_move {
            self.cells.remove(&(r, c));
            self.cells.insert((r, c + 1), cell);
        }

        // Recalculate max_col
        self.max_col = self.cells.keys().map(|(_, c)| *c).max().unwrap_or(0);
    }
}
