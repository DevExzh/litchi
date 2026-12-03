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

#[derive(Debug, Clone, Default)]
pub struct Style {
    pub name: Option<String>,
    pub show_row_headers: Option<bool>,
    pub show_col_headers: Option<bool>,
    pub show_row_stripes: Option<bool>,
    pub show_col_stripes: Option<bool>,
    pub show_last_column: Option<bool>,
}

/// Placement, captions and layout of an authored PivotTable.
#[derive(Debug, Clone)]
pub struct TableLayout<'a> {
    /// Caption of the values axis.
    pub data_caption: &'a str,
    /// Whether the values axis is placed on rows.
    pub data_on_rows: bool,
    /// Position of the values field within its axis.
    pub data_position: Option<u32>,
    /// Custom grand-total caption.
    pub grand_total_caption: Option<&'a str>,
    /// Display row grand totals.
    pub row_grand_totals: bool,
    /// Display column grand totals.
    pub col_grand_totals: bool,
    /// Caption for error values.
    pub error_caption: Option<&'a str>,
    /// Caption for missing values.
    pub missing_caption: Option<&'a str>,
    /// Display the error caption.
    pub show_error: bool,
    /// Display the missing-value caption.
    pub show_missing: bool,
    /// Arrange page fields across before starting another row.
    pub page_over_then_down: bool,
    /// Number of page fields before wrapping.
    pub page_wrap: u32,
    /// Merge the cells of row and column labels.
    pub merge_item: bool,
    /// Include hidden page items in subtotals.
    pub subtotal_hidden_items: bool,
    /// Use compact layout for new fields.
    pub compact: bool,
    /// Use outline layout for new fields.
    pub outline: bool,
    /// Display the values field in compact layout.
    pub compact_data: bool,
    /// Display the values field in outline layout.
    pub outline_data: bool,
    /// Display classic in-grid drop zones.
    pub grid_drop_zones: bool,
    /// Indentation of labels in compact layout.
    pub indent: u32,
    /// Display field headers.
    pub show_headers: bool,
    /// Apply the PivotTable autoformat.
    pub use_auto_formatting: bool,
    /// Legacy autoformat identifier.
    pub auto_format_id: Option<u32>,
    /// Use field headers as print titles.
    pub field_print_titles: bool,
    /// Repeat item labels on printed pages.
    pub item_print_titles: bool,
    /// Keep cell formatting on refresh.
    pub preserve_formatting: bool,
    /// Allow drilldown into source records.
    pub enable_drill: bool,
}

impl Default for TableLayout<'_> {
    fn default() -> Self {
        Self {
            data_caption: "Values",
            data_on_rows: false,
            data_position: None,
            grand_total_caption: None,
            row_grand_totals: true,
            col_grand_totals: true,
            error_caption: None,
            missing_caption: None,
            show_error: false,
            show_missing: true,
            page_over_then_down: false,
            page_wrap: 0,
            merge_item: false,
            subtotal_hidden_items: false,
            compact: false,
            outline: false,
            compact_data: false,
            outline_data: false,
            grid_drop_zones: true,
            indent: 0,
            show_headers: true,
            use_auto_formatting: true,
            auto_format_id: None,
            field_print_titles: false,
            item_print_titles: true,
            preserve_formatting: true,
            enable_drill: true,
        }
    }
}
