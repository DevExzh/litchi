//! What a workbook form gives the shared chart code: its cells and a few
//! facts about the package.

use litchi_core::FileFormat;

use crate::error::Result;

/// The stored value of a cell, for a formula its cached result.
pub(crate) enum Stored {
    Empty,
    Number(f64),
    Text(String),
    Bool(bool),
    /// A date stored as text, as its serial number; `None` for a text that
    /// is not a date.
    #[cfg_attr(
        not(feature = "xlsx"),
        allow(dead_code, reason = "binary workbooks store dates as numbers")
    )]
    Date(Option<f64>),
    /// An error value, or one a chart cannot plot.
    Other,
}

/// One worksheet a chart takes cells from. Coordinates are zero-based.
pub(crate) trait Cells {
    fn name(&self) -> &str;
    fn stored(&self, row: u32, column: u32) -> Result<Stored>;
    /// The number format code of the cell's own style, empty for none.
    fn format_code(&self, row: u32, column: u32) -> Result<String>;
}

/// The workbook a chart edit runs on, and the worksheet that holds the
/// chart.
pub(crate) trait Host {
    fn format(&self) -> FileFormat;
    /// The worksheet with this name, or the chart's own one.
    fn sheet(&self, name: Option<&str>) -> Result<Option<Box<dyn Cells + '_>>>;
    fn has_theme(&self) -> Result<bool>;
    /// The number of charts on the chart's worksheet.
    fn chart_count(&self) -> Result<usize>;
}
