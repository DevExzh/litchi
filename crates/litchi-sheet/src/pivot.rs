//! Worksheet pivot reports shared by the XML and binary Excel formats.

use std::collections::HashMap;

/// The worksheet area occupied by a pivot field.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PivotAxis {
    Row,
    Column,
    Filter,
    Data,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PivotValueFunction {
    Sum,
    Count,
    Average,
    Min,
    Max,
    /// Count of numeric values.
    CountNums,
    /// Product of the values.
    Product,
    /// Sample standard deviation.
    StdDev,
    /// Population standard deviation.
    StdDevP,
    /// Sample variance.
    Var,
    /// Population variance.
    VarP,
    Custom,
}

#[derive(Debug, Clone)]
pub struct PivotFieldRole {
    pub field_name: String,
    pub axis: PivotAxis,
    pub position: u32,
}

#[derive(Debug, Clone)]
pub struct PivotDataField {
    pub field_name: String,
    pub function: PivotValueFunction,
    pub display_name: Option<String>,
}

#[derive(Debug, Clone, Default)]
pub struct PivotTable {
    pub name: String,
    /// External source workbook URI, when the cache is linked to another workbook.
    pub source_workbook: Option<String>,
    /// Defined name used as the worksheet source, when the cache uses a named range.
    pub source_name: Option<String>,
    pub source_sheet: Option<String>,
    pub source_ref: Option<String>,
    pub field_names: Vec<String>,
    pub sheet_name: String,
    pub cache_id: u32,
    pub location_ref: String,
    /// Axis and zero-based position of the values pseudo-field when present.
    pub data_layout: Option<(PivotAxis, usize)>,
    pub row_fields: Vec<PivotFieldRole>,
    pub column_fields: Vec<PivotFieldRole>,
    pub filter_fields: Vec<PivotFieldRole>,
    pub data_fields: Vec<PivotDataField>,
}

impl PivotTable {
    #[must_use]
    pub fn fields_by_axis(&self, axis: PivotAxis) -> &[PivotFieldRole] {
        match axis {
            PivotAxis::Row => &self.row_fields,
            PivotAxis::Column => &self.column_fields,
            PivotAxis::Filter => &self.filter_fields,
            PivotAxis::Data => &[],
        }
    }

    #[must_use]
    pub fn data_fields_map(&self) -> HashMap<&str, &PivotDataField> {
        let mut map = HashMap::with_capacity(self.data_fields.len());
        for field in &self.data_fields {
            map.insert(field.field_name.as_str(), field);
        }
        map
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum SortType {
    Manual,
    Ascending,
    Descending,
}

impl SortType {
    #[must_use]
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::Manual => "manual",
            Self::Ascending => "ascending",
            Self::Descending => "descending",
        }
    }

    #[must_use]
    pub fn parse_str(value: &str) -> Self {
        match value {
            "ascending" => Self::Ascending,
            "descending" => Self::Descending,
            _ => Self::Manual,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct Style {
    pub name: Option<String>,
    pub show_row_headers: Option<bool>,
    pub show_col_headers: Option<bool>,
    pub show_row_stripes: Option<bool>,
    pub show_col_stripes: Option<bool>,
    pub show_last_column: Option<bool>,
}

/// Report form shared by the view and its axis fields.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Layout {
    Compact,
    Outline,
    Tabular,
    /// Tabular layout with in-grid field drop zones.
    Classic,
}

/// Presentation settings. Unspecified settings are preserved on edit.
#[derive(Debug, Clone, Default)]
pub struct Settings {
    pub name: Option<String>,
    pub style: Style,
    pub row_grand_totals: Option<bool>,
    pub col_grand_totals: Option<bool>,
    pub grand_total_caption: Option<String>,
    pub layout: Option<Layout>,
    /// Insert a blank row after each group of the outermost row field.
    pub blank_rows: Option<bool>,
    /// Default subtotal for the outer row field, or the outer column field
    /// when there are no row fields. Edits target the outer field of each axis.
    pub subtotals: Option<bool>,
    /// Apply a default subtotal to every row and column field on edit.
    pub default_subtotal: Option<bool>,
    /// Repeat outer item labels, or turn off repetition on both axes.
    pub repeat_labels: Option<bool>,
}

/// A pivot view with display settings and cache-backed field names.
#[derive(Debug, Clone, Default)]
pub struct Report {
    pub table: PivotTable,
    pub settings: Settings,
    /// Refresh policy if the table has a readable cache.
    pub refresh_on_load: Option<bool>,
    /// Whether the values field is placed on rows.
    pub data_on_rows: bool,
    /// Caption used for the values field.
    pub data_caption: String,
    /// Whether any axis field requests repeated labels.
    pub repeat_labels: bool,
    /// Whether an axis field is also a data field.
    pub axis_as_data_field: bool,
    /// Axis fields with at least one collapsed item.
    pub collapsed_fields: Vec<String>,
    /// Axis fields with explicit ascending or descending sort order.
    pub sorted_fields: Vec<(String, SortType)>,
    /// Number format IDs in data field order. An absent ID inherits formatting.
    pub number_formats: Vec<Option<u32>>,
}

pub mod cache;
pub mod calculate;
pub mod fields;
pub mod keep;

#[derive(Debug, Clone)]
pub struct Location {
    pub reference: String,
    pub first_header_row: u32,
    pub first_data_row: u32,
    pub first_data_col: u32,
    pub row_page_count: Option<u32>,
    pub col_page_count: Option<u32>,
}

impl Default for Location {
    fn default() -> Self {
        Self {
            reference: String::new(),
            first_header_row: 1,
            first_data_row: 1,
            first_data_col: 1,
            row_page_count: None,
            col_page_count: None,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum ItemType {
    Data,
    Default,
    Sum,
    CountA,
    Avg,
    Max,
    Min,
    Product,
    Count,
    StdDev,
    StdDevP,
    Var,
    VarP,
    Grand,
    Blank,
}

impl ItemType {
    #[must_use]
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::Data => "data",
            Self::Default => "default",
            Self::Sum => "sum",
            Self::CountA => "countA",
            Self::Avg => "avg",
            Self::Max => "max",
            Self::Min => "min",
            Self::Product => "product",
            Self::Count => "count",
            Self::StdDev => "stdDev",
            Self::StdDevP => "stdDevP",
            Self::Var => "var",
            Self::VarP => "varP",
            Self::Grand => "grand",
            Self::Blank => "blank",
        }
    }

    #[must_use]
    pub fn parse_str(value: &str) -> Self {
        match value {
            "default" => Self::Default,
            "sum" => Self::Sum,
            "countA" => Self::CountA,
            "avg" => Self::Avg,
            "max" => Self::Max,
            "min" => Self::Min,
            "product" => Self::Product,
            "count" => Self::Count,
            "stdDev" => Self::StdDev,
            "stdDevP" => Self::StdDevP,
            "var" => Self::Var,
            "varP" => Self::VarP,
            "grand" => Self::Grand,
            "blank" => Self::Blank,
            _ => Self::Data,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum AxisType {
    AxisRow,
    AxisCol,
    AxisPage,
    AxisValues,
}

impl AxisType {
    #[must_use]
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::AxisRow => "axisRow",
            Self::AxisCol => "axisCol",
            Self::AxisPage => "axisPage",
            Self::AxisValues => "axisValues",
        }
    }

    #[must_use]
    pub fn parse_str(value: &str) -> Self {
        match value {
            "axisCol" => Self::AxisCol,
            "axisPage" => Self::AxisPage,
            "axisValues" => Self::AxisValues,
            _ => Self::AxisRow,
        }
    }
}
