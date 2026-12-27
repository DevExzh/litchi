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
mod calculate;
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

mod grid;
mod reference;
pub use reference::Reference;
mod source;
mod view;
use crate::{Cell as Address, Rect};
use fields::Subtotal;
pub use grid::{Grid, OutputCell, Value};
use litchi_core::edit::{Refusal, RefusalKind};
pub use source::{Input, Source, identity};
pub use view::View;

/// A problem in a report request or its worksheet data.
#[derive(Debug, thiserror::Error)]
pub enum Error {
    #[error(transparent)]
    Refused(Refusal),
    #[error("the pivot table would cover cell {0}, which is in use")]
    Occupied(Address),
    #[error("\"{name}\": {reason}")]
    PivotField {
        key: &'static str,
        name: String,
        reason: &'static str,
    },
    #[error(transparent)]
    Coordinate(#[from] crate::CoordinateError),
    #[error(transparent)]
    Range(#[from] crate::RangeError),
}
type Result<T> = std::result::Result<T, Error>;
#[cold]
#[inline(never)]
fn bad(key: &'static str, reason: &'static str) -> Error {
    Error::Refused(Refusal::new(RefusalKind::InvalidValue, key, reason))
}

#[cold]
#[inline(never)]
fn unsupported(key: &'static str, reason: &'static str) -> Error {
    Error::Refused(Refusal::new(RefusalKind::UnsupportedProperty, key, reason))
}

/// A pivot over a worksheet range, defined name or table. Field names
/// identify source headings. Each value has its own aggregation function.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct Create {
    pub source: String,
    /// Top left of the output, including any report filters.
    pub position: Option<Address>,
    pub rows: Vec<String>,
    pub cols: Vec<String>,
    pub filters: Vec<String>,
    pub values: Vec<(String, Subtotal)>,
    pub settings: Settings,
    pub show_drill: Option<bool>,
}

impl Create {
    /// Check the settings specific to a new report.
    pub fn validate(&self) -> Result<()> {
        for (key, text) in [
            ("style", self.settings.style.name.as_deref()),
            (
                "grandTotalCaption",
                self.settings.grand_total_caption.as_deref(),
            ),
        ] {
            if let Some(text) = text
                && (text.trim().is_empty()
                    || text.encode_utf16().count() > 255
                    || text.chars().any(char::is_control))
            {
                return Err(bad(
                    key,
                    "expected a nonempty pivot caption of at most 255 characters",
                ));
            }
        }
        for (key, option) in [
            ("blankRows", self.settings.blank_rows),
            ("repeatLabels", self.settings.repeat_labels),
        ] {
            if option.is_some() {
                return Err(unsupported(key, "this setting requires an existing report"));
            }
        }
        if self.settings.subtotals.is_some() && self.settings.default_subtotal.is_some() {
            return Err(bad("subtotals", "use subtotals or defaultSubtotal"));
        }

        Ok(())
    }
    /// Starting cell including report filters.
    pub fn anchor(&self, sheet: usize, source: &Source) -> Result<Address> {
        let anchor = match self.position {
            Some(at) => at,
            None if source.sheet == sheet => {
                Address::at(source.area.start().row().get(), source.area.end().1 + 1)
                    .map_err(|_| bad("position", "no room after the source"))?
            },
            None => Address::at(0, 0)?,
        };

        Ok(anchor)
    }
    /// Complete the styling flags with the defaults used by Excel.
    pub fn style(&self) -> Style {
        let s = &self.settings;
        let mut style = s.style.clone();
        style.name.get_or_insert_with(|| "PivotStyleLight16".into());
        // Absent flags mean false to Excel, which stores all five and turns
        // on both headers and the last column in a new report.
        for (flag, default) in [
            (&mut style.show_row_headers, true),
            (&mut style.show_col_headers, true),
            (&mut style.show_row_stripes, false),
            (&mut style.show_col_stripes, false),
            (&mut style.show_last_column, true),
        ] {
            flag.get_or_insert(default);
        }

        style
    }
}
/// Validate or allocate a workbook-unique report name.
pub fn name(
    names: &std::collections::HashSet<Box<str>>,
    requested: Option<&str>,
    key: fn(&str) -> Box<str>,
) -> Result<String> {
    if let Some(name) = requested {
        if name.trim().is_empty()
            || name.encode_utf16().count() > 255
            || name.chars().any(char::is_control)
            || names.contains(&key(name))
        {
            return Err(bad(
                "name",
                "expected a unique pivot name of at most 255 characters",
            ));
        }
        return Ok(name.to_owned());
    }
    for i in 1..=names.len() + 1 {
        let name = format!("PivotTable{i}");
        if !names.contains(&key(&name)) {
            return Ok(name);
        }
    }
    Err(bad("name", "no available pivot name"))
}

impl Report {
    /// The worksheet area reserved by the report, including page filters.
    ///
    /// # Errors
    ///
    /// Refuses a view with incomplete layout information.
    pub fn occupied_area(&self) -> Result<Rect> {
        if self.settings.layout.is_none() {
            return Err(unsupported(
                "position",
                "cannot determine pivot filter area",
            ));
        }
        let rect = Rect::from_a1(&self.table.location_ref)?;
        let filters = self.table.filter_fields.len() as u32;
        let first =
            rect.start()
                .row()
                .get()
                .saturating_sub(if filters == 0 { 0 } else { filters + 1 });
        let left = rect.start().column().get();
        let width = rect.columns().max(if filters == 0 { 1 } else { 2 });
        Ok(Rect::at(first, left, rect.end().0, left + width)?)
    }
}
