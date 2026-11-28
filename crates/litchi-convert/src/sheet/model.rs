//! The neutral workbook model every sheet reader fills and every sheet
//! writer serializes.
//!
//! Coordinates are zero-based. Styles are indices into [`Styles`] tables;
//! strings live once in [`Workbook::strings`] and cells refer to them.

use litchi_core::RGBColor;

use super::formula::{ErrorValue, Expr};

/// A rectangular range, inclusive.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub(crate) struct Range {
    pub(crate) first_row: u32,
    pub(crate) first_column: u32,
    pub(crate) last_row: u32,
    pub(crate) last_column: u32,
}

impl Range {
    pub(crate) const fn new(
        first_row: u32,
        first_column: u32,
        last_row: u32,
        last_column: u32,
    ) -> Self {
        Self {
            first_row,
            first_column,
            last_row,
            last_column,
        }
    }

    pub(crate) const fn cell(row: u32, column: u32) -> Self {
        Self::new(row, column, row, column)
    }

    pub(crate) const fn contains(&self, row: u32, column: u32) -> bool {
        row >= self.first_row
            && row <= self.last_row
            && column >= self.first_column
            && column <= self.last_column
    }

    /// The range text, such as `A1:B2` (`A1` for one cell).
    pub(crate) fn text(&self) -> String {
        super::formula::text::range_text(
            self.first_row,
            self.first_column,
            self.last_row,
            self.last_column,
        )
    }

    /// Parses `A1` or `A1:B2`.
    pub(crate) fn parse(text: &str) -> Option<Self> {
        let (first_row, first_column, last_row, last_column) =
            super::formula::text::parse_range(text)?;
        Some(Self::new(first_row, first_column, last_row, last_column))
    }
}

/// A colour as a style refers to it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum Color {
    /// The application's automatic colour.
    #[default]
    Auto,
    /// An entry of the indexed palette.
    Indexed(u16),
    /// An explicit colour.
    Rgb(RGBColor),
    /// A theme colour slot with a tint in thousandths (-1000..=1000).
    Theme { slot: u8, tint: i16 },
}

/// Underline style of a font.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum Underline {
    #[default]
    None,
    Single,
    Double,
    SingleAccounting,
    DoubleAccounting,
}

/// Vertical position of a font.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum Script {
    #[default]
    Baseline,
    Superscript,
    Subscript,
}

/// A font.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct Font {
    pub(crate) name: String,
    /// Height in twentieths of a point.
    pub(crate) height: u16,
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) strike: bool,
    pub(crate) outline: bool,
    pub(crate) shadow: bool,
    pub(crate) underline: Underline,
    pub(crate) script: Script,
    pub(crate) color: Color,
    pub(crate) family: u8,
    pub(crate) charset: u8,
}

impl Default for Font {
    fn default() -> Self {
        Self {
            name: "Arial".to_owned(),
            height: 200,
            bold: false,
            italic: false,
            strike: false,
            outline: false,
            shadow: false,
            underline: Underline::None,
            script: Script::Baseline,
            color: Color::Auto,
            family: 0,
            charset: 0,
        }
    }
}

/// A fill pattern; the BIFF8 `fls` numbering, which SpreadsheetML names.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum Pattern {
    #[default]
    None,
    Solid,
    MediumGray,
    DarkGray,
    LightGray,
    DarkHorizontal,
    DarkVertical,
    DarkDown,
    DarkUp,
    DarkGrid,
    DarkTrellis,
    LightHorizontal,
    LightVertical,
    LightDown,
    LightUp,
    LightGrid,
    LightTrellis,
    Gray125,
    Gray0625,
}

impl Pattern {
    pub(crate) const ALL: [Self; 19] = [
        Self::None,
        Self::Solid,
        Self::MediumGray,
        Self::DarkGray,
        Self::LightGray,
        Self::DarkHorizontal,
        Self::DarkVertical,
        Self::DarkDown,
        Self::DarkUp,
        Self::DarkGrid,
        Self::DarkTrellis,
        Self::LightHorizontal,
        Self::LightVertical,
        Self::LightDown,
        Self::LightUp,
        Self::LightGrid,
        Self::LightTrellis,
        Self::Gray125,
        Self::Gray0625,
    ];

    /// The BIFF `fls` code.
    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|pattern| *pattern == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub(crate) fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::None)
    }

    pub(crate) const fn xml(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Solid => "solid",
            Self::MediumGray => "mediumGray",
            Self::DarkGray => "darkGray",
            Self::LightGray => "lightGray",
            Self::DarkHorizontal => "darkHorizontal",
            Self::DarkVertical => "darkVertical",
            Self::DarkDown => "darkDown",
            Self::DarkUp => "darkUp",
            Self::DarkGrid => "darkGrid",
            Self::DarkTrellis => "darkTrellis",
            Self::LightHorizontal => "lightHorizontal",
            Self::LightVertical => "lightVertical",
            Self::LightDown => "lightDown",
            Self::LightUp => "lightUp",
            Self::LightGrid => "lightGrid",
            Self::LightTrellis => "lightTrellis",
            Self::Gray125 => "gray125",
            Self::Gray0625 => "gray0625",
        }
    }
}

/// A fill.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub(crate) struct Fill {
    pub(crate) pattern: Pattern,
    pub(crate) foreground: Color,
    pub(crate) background: Color,
    /// The source was a gradient, approximated by its first stop.
    pub(crate) gradient: bool,
}

/// A border line style; the BIFF numbering, which SpreadsheetML names.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum LineStyle {
    #[default]
    None,
    Thin,
    Medium,
    Dashed,
    Dotted,
    Thick,
    Double,
    Hair,
    MediumDashed,
    DashDot,
    MediumDashDot,
    DashDotDot,
    MediumDashDotDot,
    SlantDashDot,
}

impl LineStyle {
    pub(crate) const ALL: [Self; 14] = [
        Self::None,
        Self::Thin,
        Self::Medium,
        Self::Dashed,
        Self::Dotted,
        Self::Thick,
        Self::Double,
        Self::Hair,
        Self::MediumDashed,
        Self::DashDot,
        Self::MediumDashDot,
        Self::DashDotDot,
        Self::MediumDashDotDot,
        Self::SlantDashDot,
    ];

    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|style| *style == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub(crate) fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::None)
    }

    pub(crate) const fn xml(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Thin => "thin",
            Self::Medium => "medium",
            Self::Dashed => "dashed",
            Self::Dotted => "dotted",
            Self::Thick => "thick",
            Self::Double => "double",
            Self::Hair => "hair",
            Self::MediumDashed => "mediumDashed",
            Self::DashDot => "dashDot",
            Self::MediumDashDot => "mediumDashDot",
            Self::DashDotDot => "dashDotDot",
            Self::MediumDashDotDot => "mediumDashDotDot",
            Self::SlantDashDot => "slantDashDot",
        }
    }

    pub(crate) fn from_xml(text: &str) -> Self {
        Self::ALL
            .into_iter()
            .find(|style| style.xml() == text)
            .unwrap_or(Self::None)
    }
}

/// One border line.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) struct Line {
    pub(crate) style: LineStyle,
    pub(crate) color: Color,
}

/// The borders of a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) struct Border {
    pub(crate) left: Line,
    pub(crate) right: Line,
    pub(crate) top: Line,
    pub(crate) bottom: Line,
    pub(crate) diagonal: Line,
    pub(crate) diagonal_up: bool,
    pub(crate) diagonal_down: bool,
}

/// Horizontal alignment; the BIFF numbering.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum HAlign {
    #[default]
    General,
    Left,
    Center,
    Right,
    Fill,
    Justify,
    CenterContinuous,
    Distributed,
}

impl HAlign {
    pub(crate) const ALL: [Self; 8] = [
        Self::General,
        Self::Left,
        Self::Center,
        Self::Right,
        Self::Fill,
        Self::Justify,
        Self::CenterContinuous,
        Self::Distributed,
    ];

    pub(crate) const fn xml(self) -> &'static str {
        match self {
            Self::General => "general",
            Self::Left => "left",
            Self::Center => "center",
            Self::Right => "right",
            Self::Fill => "fill",
            Self::Justify => "justify",
            Self::CenterContinuous => "centerContinuous",
            Self::Distributed => "distributed",
        }
    }

    pub(crate) fn from_xml(text: &str) -> Self {
        Self::ALL
            .into_iter()
            .find(|align| align.xml() == text)
            .unwrap_or(Self::General)
    }

    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|align| *align == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub(crate) fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::General)
    }
}

/// Vertical alignment; the BIFF numbering.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum VAlign {
    Top,
    Center,
    #[default]
    Bottom,
    Justify,
    Distributed,
}

impl VAlign {
    pub(crate) const ALL: [Self; 5] = [
        Self::Top,
        Self::Center,
        Self::Bottom,
        Self::Justify,
        Self::Distributed,
    ];

    pub(crate) const fn xml(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
            Self::Justify => "justify",
            Self::Distributed => "distributed",
        }
    }

    pub(crate) fn from_xml(text: &str) -> Self {
        Self::ALL
            .into_iter()
            .find(|align| align.xml() == text)
            .unwrap_or(Self::Bottom)
    }

    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|align| *align == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(2)
    }

    pub(crate) fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::Bottom)
    }
}

/// Cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) struct Alignment {
    pub(crate) horizontal: HAlign,
    pub(crate) vertical: VAlign,
    pub(crate) wrap: bool,
    pub(crate) shrink: bool,
    /// 0-90 counter-clockwise, 91-180 clockwise (90 + degrees), 255 stacked.
    pub(crate) rotation: u8,
    pub(crate) indent: u8,
    /// 0 context, 1 left-to-right, 2 right-to-left.
    pub(crate) reading_order: u8,
}

/// A cell format (XF).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct Xf {
    pub(crate) font: u32,
    pub(crate) number_format: u16,
    pub(crate) fill: u32,
    pub(crate) border: u32,
    pub(crate) alignment: Alignment,
    pub(crate) locked: bool,
    pub(crate) hidden: bool,
    pub(crate) quote_prefix: bool,
    /// The named-style XF this format inherits from (index into
    /// [`Styles::style_xfs`]); `None` on a style XF itself.
    pub(crate) parent: Option<u32>,
}

impl Default for Xf {
    fn default() -> Self {
        Self {
            font: 0,
            number_format: 0,
            fill: 0,
            border: 0,
            alignment: Alignment::default(),
            locked: true,
            hidden: false,
            quote_prefix: false,
            parent: Some(0),
        }
    }
}

/// A named cell style.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct CellStyle {
    pub(crate) name: String,
    /// Index into [`Styles::style_xfs`].
    pub(crate) xf: u32,
    /// Built-in style id and outline level, for built-in styles.
    pub(crate) builtin: Option<(u8, u8)>,
    pub(crate) hidden: bool,
}

/// The style tables of a workbook.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Styles {
    pub(crate) fonts: Vec<Font>,
    /// Custom number formats by id (built-in ids need no entry).
    pub(crate) number_formats: Vec<(u16, String)>,
    pub(crate) fills: Vec<Fill>,
    pub(crate) borders: Vec<Border>,
    /// Named-style formats.
    pub(crate) style_xfs: Vec<Xf>,
    /// Cell formats; cells refer to these.
    pub(crate) cell_xfs: Vec<Xf>,
    pub(crate) cell_styles: Vec<CellStyle>,
    /// Differential formats of conditional formatting.
    pub(crate) dxfs: Vec<Dxf>,
}

impl Default for Styles {
    fn default() -> Self {
        Self {
            fonts: vec![Font::default()],
            number_formats: Vec::new(),
            fills: vec![
                Fill::default(),
                Fill {
                    pattern: Pattern::Gray125,
                    ..Fill::default()
                },
            ],
            borders: vec![Border::default()],
            style_xfs: vec![Xf {
                parent: None,
                ..Xf::default()
            }],
            cell_xfs: vec![Xf::default()],
            cell_styles: vec![CellStyle {
                name: "Normal".to_owned(),
                xf: 0,
                builtin: Some((0, 0)),
                hidden: false,
            }],
            dxfs: Vec::new(),
        }
    }
}

impl Styles {
    /// The number-format code of `id`: a custom code, or the built-in one.
    pub(crate) fn number_format_code(&self, id: u16) -> Option<String> {
        self.number_formats
            .iter()
            .find(|(held, _)| *held == id)
            .map(|(_, code)| code.clone())
            .or_else(|| super::numfmt::builtin(id).map(str::to_owned))
    }
}

/// A differential format.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub(crate) struct Dxf {
    pub(crate) font_color: Option<Color>,
    pub(crate) bold: Option<bool>,
    pub(crate) italic: Option<bool>,
    pub(crate) strike: Option<bool>,
    pub(crate) underline: Option<Underline>,
    pub(crate) fill: Option<Fill>,
    pub(crate) border: Option<Border>,
    pub(crate) number_format: Option<(u16, String)>,
}

/// A formatting run of rich text.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct Run {
    /// First UTF-16 code unit the run covers.
    pub(crate) start: u32,
    /// Index into [`Styles::fonts`].
    pub(crate) font: u32,
}

/// Phonetic guide text of a string.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct Phonetic {
    pub(crate) text: String,
    /// `(base start, base end, phonetic start, phonetic end)` in UTF-16 units.
    pub(crate) runs: Vec<(u32, u32, u32, u32)>,
    pub(crate) font: u32,
}

/// A string value, possibly with formatting runs and phonetic text.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub(crate) struct RichText {
    pub(crate) text: String,
    pub(crate) runs: Vec<Run>,
    pub(crate) phonetic: Option<Phonetic>,
}

impl RichText {
    pub(crate) fn plain(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            runs: Vec::new(),
            phonetic: None,
        }
    }
}

/// A cell value (for a formula cell, its cached result).
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) enum Value {
    #[default]
    Blank,
    Number(f64),
    /// Index into [`Workbook::strings`].
    Text(u32),
    Bool(bool),
    Error(ErrorValue),
}

/// How a formula owns its cells.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum FormulaKind {
    Normal,
    /// An array formula entered over `range`, anchored at its first cell.
    Array(Range),
}

/// A cell formula.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Formula {
    pub(crate) expr: Expr,
    pub(crate) kind: FormulaKind,
}

/// One stored cell.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Cell {
    pub(crate) row: u32,
    pub(crate) column: u32,
    /// Index into [`Styles::cell_xfs`].
    pub(crate) xf: u32,
    pub(crate) value: Value,
    pub(crate) formula: Option<Box<Formula>>,
}

/// Row properties.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub(crate) struct RowInfo {
    /// Height in twentieths of a point, when custom.
    pub(crate) height: Option<u16>,
    pub(crate) hidden: bool,
    pub(crate) outline: u8,
    pub(crate) collapsed: bool,
    /// Row format, index into [`Styles::cell_xfs`].
    pub(crate) xf: Option<u32>,
}

/// Properties of a span of columns.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct ColumnInfo {
    pub(crate) first: u32,
    pub(crate) last: u32,
    /// Width in characters of the default font's digit.
    pub(crate) width: Option<f64>,
    pub(crate) hidden: bool,
    pub(crate) outline: u8,
    pub(crate) collapsed: bool,
    pub(crate) xf: Option<u32>,
}

/// Sheet visibility.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum Visibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

/// Sheet kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum SheetKind {
    #[default]
    Worksheet,
    Chart,
    Macro,
    Dialog,
}

/// The pane layout of a sheet view.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Pane {
    /// Frozen rows and columns, with the top-left cell of the bottom-right
    /// pane.
    Frozen {
        rows: u32,
        columns: u32,
        top_row: u32,
        left_column: u32,
    },
    /// Split panes; positions in twentieths of a point.
    Split {
        x: f64,
        y: f64,
        top_row: u32,
        left_column: u32,
    },
}

/// The view settings of a sheet.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct SheetView {
    pub(crate) selected: bool,
    pub(crate) gridlines: bool,
    pub(crate) headers: bool,
    pub(crate) zeros: bool,
    pub(crate) right_to_left: bool,
    pub(crate) formulas: bool,
    pub(crate) page_layout_break: bool,
    pub(crate) zoom: Option<u16>,
    pub(crate) top_row: u32,
    pub(crate) left_column: u32,
    pub(crate) pane: Option<Pane>,
    pub(crate) active_cell: Option<(u32, u32)>,
    pub(crate) selection: Vec<Range>,
}

impl Default for SheetView {
    fn default() -> Self {
        Self {
            selected: false,
            gridlines: true,
            headers: true,
            zeros: true,
            right_to_left: false,
            formulas: false,
            page_layout_break: false,
            zoom: None,
            top_row: 0,
            left_column: 0,
            pane: None,
            active_cell: None,
            selection: Vec::new(),
        }
    }
}

/// A hyperlink.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Hyperlink {
    pub(crate) range: Range,
    /// An external target (URL, file or mail address).
    pub(crate) target: Option<String>,
    /// A location inside the workbook, or the fragment of the target.
    pub(crate) location: Option<String>,
    pub(crate) display: Option<String>,
    pub(crate) tooltip: Option<String>,
}

/// A cell note.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Comment {
    pub(crate) row: u32,
    pub(crate) column: u32,
    pub(crate) author: String,
    pub(crate) text: String,
    pub(crate) visible: bool,
}

/// Page setup and print settings.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct PageSetup {
    pub(crate) paper_size: Option<u16>,
    pub(crate) scale: Option<u16>,
    pub(crate) fit_width: Option<u16>,
    pub(crate) fit_height: Option<u16>,
    pub(crate) landscape: Option<bool>,
    /// Margins in inches: left, right, top, bottom, header, footer.
    pub(crate) margins: Option<[f64; 6]>,
    pub(crate) center_horizontally: bool,
    pub(crate) center_vertically: bool,
    pub(crate) print_gridlines: bool,
    pub(crate) print_headings: bool,
    pub(crate) header: Option<String>,
    pub(crate) footer: Option<String>,
    pub(crate) fit_to_page: bool,
    /// Rows after which a manual break sits (break before row `n`).
    pub(crate) row_breaks: Vec<u32>,
    pub(crate) column_breaks: Vec<u32>,
}

/// A comparison operator of data validation and conditional formatting,
/// in the BIFF8 data-validation order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum CompareOp {
    #[default]
    Between,
    NotBetween,
    Equal,
    NotEqual,
    Greater,
    Less,
    GreaterOrEqual,
    LessOrEqual,
}

impl CompareOp {
    pub(crate) const ALL: [Self; 8] = [
        Self::Between,
        Self::NotBetween,
        Self::Equal,
        Self::NotEqual,
        Self::Greater,
        Self::Less,
        Self::GreaterOrEqual,
        Self::LessOrEqual,
    ];

    /// The BIFF8 data-validation code (conditional formats add one).
    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|op| *op == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub(crate) fn from_code(code: u8) -> Self {
        Self::ALL
            .get(usize::from(code))
            .copied()
            .unwrap_or(Self::Between)
    }

    pub(crate) const fn xml(self) -> &'static str {
        match self {
            Self::Between => "between",
            Self::NotBetween => "notBetween",
            Self::Equal => "equal",
            Self::NotEqual => "notEqual",
            Self::Greater => "greaterThan",
            Self::Less => "lessThan",
            Self::GreaterOrEqual => "greaterThanOrEqual",
            Self::LessOrEqual => "lessThanOrEqual",
        }
    }

    pub(crate) fn from_xml(text: &str) -> Option<Self> {
        Self::ALL.into_iter().find(|op| op.xml() == text)
    }
}

/// The kind of value a data validation admits, in BIFF8 and
/// SpreadsheetML order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub(crate) enum DvKind {
    #[default]
    Any,
    Whole,
    Decimal,
    List,
    Date,
    Time,
    TextLength,
    Custom,
}

impl DvKind {
    pub(crate) const ALL: [Self; 8] = [
        Self::Any,
        Self::Whole,
        Self::Decimal,
        Self::List,
        Self::Date,
        Self::Time,
        Self::TextLength,
        Self::Custom,
    ];

    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|kind| *kind == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub(crate) fn from_code(code: u8) -> Self {
        Self::ALL
            .get(usize::from(code))
            .copied()
            .unwrap_or(Self::Any)
    }

    pub(crate) const fn xml(self) -> &'static str {
        match self {
            Self::Any => "none",
            Self::Whole => "whole",
            Self::Decimal => "decimal",
            Self::List => "list",
            Self::Date => "date",
            Self::Time => "time",
            Self::TextLength => "textLength",
            Self::Custom => "custom",
        }
    }
}

/// A data validation.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Validation {
    pub(crate) ranges: Vec<Range>,
    pub(crate) kind: DvKind,
    pub(crate) operator: CompareOp,
    /// 0 stop, 1 warning, 2 information.
    pub(crate) error_style: u8,
    pub(crate) allow_blank: bool,
    pub(crate) show_dropdown: bool,
    pub(crate) show_input: bool,
    pub(crate) show_error: bool,
    pub(crate) prompt_title: Option<String>,
    pub(crate) prompt: Option<String>,
    pub(crate) error_title: Option<String>,
    pub(crate) error: Option<String>,
    /// For an explicit list, a text constant with comma-separated items.
    pub(crate) formula1: Option<Expr>,
    pub(crate) formula2: Option<Expr>,
}

/// The test of a conditional-format rule.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum CfRule {
    CellIs {
        operator: CompareOp,
        formulas: Vec<Expr>,
    },
    Expression(Expr),
    Top {
        top: bool,
        percent: bool,
        rank: u16,
    },
}

/// A conditional-format rule over its ranges.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ConditionalFormat {
    pub(crate) ranges: Vec<Range>,
    pub(crate) rule: CfRule,
    pub(crate) style: Dxf,
    pub(crate) stop_if_true: bool,
}

/// Sheet protection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) struct SheetProtection {
    pub(crate) protected: bool,
    pub(crate) objects: bool,
    pub(crate) scenarios: bool,
    pub(crate) password_hash: Option<u16>,
}

/// A worksheet, chart sheet or macro sheet.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Sheet {
    pub(crate) name: String,
    pub(crate) kind: SheetKind,
    pub(crate) visibility: Visibility,
    pub(crate) tab_color: Option<Color>,
    /// Cells sorted by row, then column.
    pub(crate) cells: Vec<Cell>,
    pub(crate) rows: std::collections::BTreeMap<u32, RowInfo>,
    pub(crate) columns: Vec<ColumnInfo>,
    pub(crate) merges: Vec<Range>,
    /// Default row height in twentieths of a point.
    pub(crate) default_row_height: Option<u16>,
    /// Default column width in characters.
    pub(crate) default_column_width: Option<f64>,
    pub(crate) outline_below: bool,
    pub(crate) outline_right: bool,
    pub(crate) view: SheetView,
    pub(crate) hyperlinks: Vec<Hyperlink>,
    pub(crate) comments: Vec<Comment>,
    pub(crate) page_setup: PageSetup,
    pub(crate) protection: SheetProtection,
    pub(crate) autofilter: Option<Range>,
    pub(crate) validations: Vec<Validation>,
    pub(crate) conditional_formats: Vec<ConditionalFormat>,
}

impl Sheet {
    pub(crate) fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            outline_below: true,
            outline_right: true,
            ..Self::default()
        }
    }

    /// Sorts cells into row-major order and keeps the last of duplicates.
    pub(crate) fn normalize(&mut self) {
        self.cells.sort_by_key(|cell| (cell.row, cell.column));
        let mut kept: Vec<Cell> = Vec::with_capacity(self.cells.len());
        for cell in self.cells.drain(..) {
            match kept.last_mut() {
                Some(last) if last.row == cell.row && last.column == cell.column => *last = cell,
                _ => kept.push(cell),
            }
        }
        self.cells = kept;
    }

    /// The used range of the cells, if any.
    pub(crate) fn extent(&self) -> Option<Range> {
        let first = self.cells.first()?;
        let mut range = Range::cell(first.row, first.column);
        for cell in &self.cells {
            range.first_column = range.first_column.min(cell.column);
            range.last_column = range.last_column.max(cell.column);
            range.last_row = range.last_row.max(cell.row);
        }
        Some(range)
    }
}

/// The scope of a defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum NameScope {
    Workbook,
    /// A sheet, by index into [`Workbook::sheets`].
    Sheet(usize),
}

/// A defined name.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct DefinedName {
    /// The name; built-in names use their bare BIFF names (`Print_Area`),
    /// not the `_xlnm.` prefix.
    pub(crate) name: String,
    pub(crate) builtin: Option<BuiltinName>,
    pub(crate) scope: NameScope,
    pub(crate) hidden: bool,
    /// A function or command name (macro).
    pub(crate) function: bool,
    pub(crate) comment: Option<String>,
    /// `None` when the source formula could not be read.
    pub(crate) formula: Option<Expr>,
}

/// A built-in defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum BuiltinName {
    ConsolidateArea,
    AutoOpen,
    AutoClose,
    Extract,
    Database,
    Criteria,
    PrintArea,
    PrintTitles,
    Recorder,
    DataForm,
    AutoActivate,
    AutoDeactivate,
    SheetTitle,
    FilterDatabase,
}

impl BuiltinName {
    pub(crate) const ALL: [Self; 14] = [
        Self::ConsolidateArea,
        Self::AutoOpen,
        Self::AutoClose,
        Self::Extract,
        Self::Database,
        Self::Criteria,
        Self::PrintArea,
        Self::PrintTitles,
        Self::Recorder,
        Self::DataForm,
        Self::AutoActivate,
        Self::AutoDeactivate,
        Self::SheetTitle,
        Self::FilterDatabase,
    ];

    /// The BIFF built-in name code.
    pub(crate) fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|name| *name == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub(crate) fn from_code(code: u8) -> Option<Self> {
        Self::ALL.get(usize::from(code)).copied()
    }

    /// The bare name, as BIFF8 shows it and SpreadsheetML prefixes with
    /// `_xlnm.`.
    pub(crate) const fn name(self) -> &'static str {
        match self {
            Self::ConsolidateArea => "Consolidate_Area",
            Self::AutoOpen => "Auto_Open",
            Self::AutoClose => "Auto_Close",
            Self::Extract => "Extract",
            Self::Database => "Database",
            Self::Criteria => "Criteria",
            Self::PrintArea => "Print_Area",
            Self::PrintTitles => "Print_Titles",
            Self::Recorder => "Recorder",
            Self::DataForm => "Data_Form",
            Self::AutoActivate => "Auto_Activate",
            Self::AutoDeactivate => "Auto_Deactivate",
            Self::SheetTitle => "Sheet_Title",
            Self::FilterDatabase => "_FilterDatabase",
        }
    }

    pub(crate) fn from_name(name: &str) -> Option<Self> {
        let bare = name.strip_prefix("_xlnm.").unwrap_or(name);
        Self::ALL
            .into_iter()
            .find(|builtin| builtin.name().eq_ignore_ascii_case(bare))
    }
}

/// An external workbook formulas refer to.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub(crate) struct ExternalBook {
    /// The target path or URL.
    pub(crate) target: String,
    pub(crate) sheets: Vec<String>,
    /// Names defined in the external book that formulas use.
    pub(crate) names: Vec<String>,
}

/// Workbook protection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) struct WorkbookProtection {
    pub(crate) structure: bool,
    pub(crate) windows: bool,
    pub(crate) password_hash: Option<u16>,
}

/// A workbook.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Workbook {
    pub(crate) sheets: Vec<Sheet>,
    pub(crate) active_sheet: usize,
    pub(crate) first_visible_sheet: usize,
    pub(crate) date1904: bool,
    pub(crate) names: Vec<DefinedName>,
    pub(crate) styles: Styles,
    pub(crate) strings: Vec<RichText>,
    pub(crate) external_books: Vec<ExternalBook>,
    pub(crate) properties: litchi_core::Metadata,
    pub(crate) protection: WorkbookProtection,
    /// The 56 colours of the BIFF8 palette (indices 8..=63), when the
    /// source customized them.
    pub(crate) palette: Option<Vec<RGBColor>>,
    /// The 12 theme colours (dk1, lt1, dk2, lt2, accent1-6, hlink,
    /// folHlink), when the source has a theme.
    pub(crate) theme_colors: Option<Vec<RGBColor>>,
}

impl Workbook {
    /// The index of the sheet named `name`, compared case-insensitively.
    pub(crate) fn sheet_index(&self, name: &str) -> Option<usize> {
        self.sheets
            .iter()
            .position(|sheet| sheet.name.eq_ignore_ascii_case(name))
    }
}
