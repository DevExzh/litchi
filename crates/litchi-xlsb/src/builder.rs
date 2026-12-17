//! Typed workbook authoring, finalized as a validated package.
//!
//! [`Builder`] authors fresh content only: its [`Worksheet`] and
//! [`ChartSheet`] drafts stage cells, formulas, styles, drawings, charts and
//! the rest of their verbs, and [`Builder::build`] materializes them into a
//! validated [`crate::Package`]. The drafts reached from it live in this
//! module without a prefix; worksheet-chart drafts live under
//! [`chart`]. An opened package never hydrates into this writer: it changes
//! through [`crate::Package::edit`] and its scoped `edit_*` families.
//!
//! ```
//! use litchi_core::sheet::WorkbookTrait as _;
//! use litchi_xlsb::builder::{Builder, Worksheet};
//!
//! # fn main() -> litchi_xlsb::package::PackageResult<()> {
//! let mut builder = Builder::new();
//! let mut sheet = Worksheet::new("Sheet1");
//! sheet.set_cell(0, 0, "Hello");
//! sheet.set_cell(0, 1, 42.0);
//! builder.add_worksheet(sheet);
//! let package = builder.build()?;
//! assert_eq!(package.workbook()?.worksheet_names(), &["Sheet1"]);
//! # Ok(())
//! # }
//! ```

pub use crate::writer::{
    Anchor, AreaReference, Autofit, Body, Builder, CachedValue, CellData, CellLocation, CellMarker,
    CellReference, ChartSheet, ColumnSpan, Columns, ConnectionEndSpec, ConnectionShapeSpec,
    Coordinate32, DdeItem, DefinedName, Direction, DxfStyle, EditAs, Emu, EmuExtent, EmuOffset,
    ErrorValue, Geometry, GroupSpec, GroupTransform, Image, ImageFormat, Insets, Kind, Link,
    MAX_XLSB_EXTERNAL_CACHE_COLUMNS, MAX_XLSB_EXTERNAL_CACHE_ROWS, MAX_XLSB_EXTERNAL_CACHED_VALUES,
    NameFormula, NameFormulaKind, ObjectSpec, OleItem, Paragraph, Part, Preset, Properties, Run,
    ShapeSpec, SheetProtection, SheetRange, StylesWriter, TextSize, Underline, ValueMatrix,
    VerticalAnchor, Worksheet, Wrap,
};

/// Formatting and pronunciation for a scalar string cell.
#[derive(Debug, Clone, Default)]
pub struct CellTextFormat {
    /// Changes at UTF-16 boundaries, using fonts in the builder's style table.
    pub runs: std::sync::Arc<[crate::package::SharedStringRun]>,
    /// Pronunciation text, base ranges and the font used to display them.
    pub phonetic: Option<std::sync::Arc<crate::package::PhoneticString>>,
    /// Visibility is local to the cell, even when another cell shares the text.
    pub show_phonetic: bool,
}

/// String formatting keyed by zero-based worksheet ordinal, row and column.
pub type CellTextFormats = std::collections::BTreeMap<(usize, u32, u32), CellTextFormat>;

/// Shared worksheet-chart authoring values.
pub mod chart {
    pub use litchi_spreadsheet_drawing::chart::builder::{
        Anchor, Chart, ExternalDataPart, ExternalDataTarget, Relationship, Series, Target,
        UserShapesPart,
    };
}
