//! Worksheet pivot reports shared by the XML and binary Excel formats.

#[doc(hidden)]
pub mod read;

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

/// The calculation displayed in a PivotTable data field.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Display {
    #[default]
    Normal,
    PercentOfTotal,
    PercentOfRow,
    PercentOfCol,
    RunningTotal,
    Index,
    Difference,
    PercentDifference,
}

impl Display {
    /// SpreadsheetML spelling of the calculation.
    pub fn xml(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::PercentOfTotal => "percentOfTotal",
            Self::PercentOfRow => "percentOfRow",
            Self::PercentOfCol => "percentOfCol",
            Self::RunningTotal => "runTotal",
            Self::Index => "index",
            Self::Difference => "difference",
            Self::PercentDifference => "percentDiff",
        }
    }

    #[doc(hidden)]
    pub fn parse(value: &str) -> Option<Self> {
        use Display::*;
        [
            Normal,
            PercentOfTotal,
            PercentOfRow,
            PercentOfCol,
            RunningTotal,
            Index,
            Difference,
            PercentDifference,
        ]
        .into_iter()
        .find(|mode| mode.xml() == value)
    }

    #[doc(hidden)]
    pub fn relative(self) -> bool {
        matches!(
            self,
            Self::RunningTotal | Self::Difference | Self::PercentDifference
        )
    }
}

/// Order of the row and column labels, or of the outer rows by the first measure.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum Order {
    #[default]
    Manual,
    Ascending,
    Descending,
    CustomAscending,
    CustomDescending,
    ValueAscending,
    ValueDescending,
}

impl Order {
    #[doc(hidden)]
    pub fn custom(self) -> bool {
        !matches!(self, Self::Ascending | Self::Descending)
    }

    #[doc(hidden)]
    pub fn by_value(self) -> bool {
        matches!(self, Self::ValueAscending | Self::ValueDescending)
    }

    #[doc(hidden)]
    pub fn direction(self) -> SortType {
        match self {
            Self::Manual => SortType::Manual,
            Self::Ascending | Self::CustomAscending | Self::ValueAscending => SortType::Ascending,
            _ => SortType::Descending,
        }
    }
}

/// Optional changes to the order and selection of axis members.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct Selection {
    /// The axis order. Manual clears automatic sorting.
    pub order: Option<Order>,
    /// Rank outer row labels by the first measure, including ties.
    pub top_n: Option<u32>,
    /// Remove a stored top filter.
    pub clear_top: bool,
    /// A row field, comparison and one or two operands separated by colons.
    pub label_filter: Option<String>,
    #[doc(hidden)]
    pub saved: Option<Caption>,
}

/// Preserve separate operands even when they contain wire delimiters.
#[derive(Debug, Clone, PartialEq, Eq)]
#[doc(hidden)]
pub struct Caption {
    pub column: String,
    pub op: usize,
    pub first: String,
    pub second: String,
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
    /// Merge and center outer item labels.
    pub merge_labels: Option<bool>,
    /// Insert a blank row after each group of the outermost row field.
    pub blank_rows: Option<bool>,
    /// Default subtotal for the outer row field, or the outer column field
    /// when there are no row fields. Edits target the outer field of each axis.
    pub subtotals: Option<bool>,
    /// Apply a default subtotal to every row and column field on edit.
    pub default_subtotal: Option<bool>,
    /// Repeat outer item labels, or turn off repetition on both axes.
    /// When reading, absent for field-specific repeat settings.
    pub repeat_labels: Option<bool>,
}

/// A pivot view with display settings and cache-backed field names.
#[derive(Debug, Clone, Default)]
pub struct Report {
    pub table: PivotTable,
    /// How each measure is displayed.
    pub displays: Vec<Display>,
    /// Whether all data-field calculations are recognized.
    pub displays_known: bool,
    /// Whether the report has item selections, groups or a page layout
    /// that cannot be expressed by a new worksheet report.
    pub custom_items: bool,
    pub selection: Selection,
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

impl Report {
    /// Whether one sort direction and scope describe the entire report.
    pub fn uniform_sort(&self) -> bool {
        let Some((name, direction)) = self.sorted_fields.first() else {
            return true;
        };
        if self.selection.order.is_some_and(Order::by_value) {
            self.sorted_fields.len() == 1
                && self
                    .table
                    .row_fields
                    .first()
                    .is_some_and(|row| row.field_name == *name)
        } else {
            self.sorted_fields.len() == self.table.row_fields.len() + self.table.column_fields.len()
                && self.sorted_fields.iter().all(|(_, sort)| sort == direction)
        }
    }
}
