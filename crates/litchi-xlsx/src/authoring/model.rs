//! The neutral workbook model every sheet reader fills and every sheet
//! writer serializes.
//!
//! Coordinates are zero-based. Styles are indices into [`Styles`] tables;
//! strings live once in [`Workbook::strings`] and cells refer to them.

use litchi_core::RGBColor;

use super::formula::{ErrorValue, Expr};

/// A rectangular range, inclusive.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub struct Range {
    pub first_row: u32,
    pub first_column: u32,
    pub last_row: u32,
    pub last_column: u32,
}

impl Range {
    pub const fn new(first_row: u32, first_column: u32, last_row: u32, last_column: u32) -> Self {
        Self {
            first_row,
            first_column,
            last_row,
            last_column,
        }
    }

    pub const fn cell(row: u32, column: u32) -> Self {
        Self::new(row, column, row, column)
    }

    /// The range text, such as `A1:B2` (`A1` for one cell).
    pub fn text(&self) -> String {
        super::formula::text::range_text(
            self.first_row,
            self.first_column,
            self.last_row,
            self.last_column,
        )
    }

    /// Parses `A1` or `A1:B2`.
    pub fn parse(text: &str) -> Option<Self> {
        let (first_row, first_column, last_row, last_column) =
            super::formula::text::parse_range(text)?;
        Some(Self::new(first_row, first_column, last_row, last_column))
    }
}

/// A colour as a style refers to it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Color {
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
pub enum Underline {
    #[default]
    None,
    Single,
    Double,
    SingleAccounting,
    DoubleAccounting,
}

/// Vertical position of a font.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Script {
    #[default]
    Baseline,
    Superscript,
    Subscript,
}

/// A font.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Font {
    pub name: String,
    /// Height in twentieths of a point.
    pub height: u16,
    pub bold: bool,
    pub italic: bool,
    pub strike: bool,
    pub outline: bool,
    pub shadow: bool,
    pub underline: Underline,
    pub script: Script,
    pub color: Color,
    pub family: u8,
    pub charset: u8,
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
pub enum Pattern {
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
    pub const ALL: [Self; 19] = [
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

    pub fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::None)
    }

    pub const fn xml(self) -> &'static str {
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
pub struct Fill {
    pub pattern: Pattern,
    pub foreground: Color,
    pub background: Color,
    /// The source was a gradient, approximated by its first stop.
    pub gradient: bool,
}

/// A border line style; the BIFF numbering, which SpreadsheetML names.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum LineStyle {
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
    pub const ALL: [Self; 14] = [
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

    pub fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|style| *style == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::None)
    }

    pub const fn xml(self) -> &'static str {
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

    pub fn from_xml(text: &str) -> Self {
        Self::ALL
            .into_iter()
            .find(|style| style.xml() == text)
            .unwrap_or(Self::None)
    }
}

/// One border line.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Line {
    pub style: LineStyle,
    pub color: Color,
}

/// The borders of a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Border {
    pub left: Line,
    pub right: Line,
    pub top: Line,
    pub bottom: Line,
    pub diagonal: Line,
    pub diagonal_up: bool,
    pub diagonal_down: bool,
}

/// Horizontal alignment; the BIFF numbering.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum HAlign {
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
    pub const ALL: [Self; 8] = [
        Self::General,
        Self::Left,
        Self::Center,
        Self::Right,
        Self::Fill,
        Self::Justify,
        Self::CenterContinuous,
        Self::Distributed,
    ];

    pub const fn xml(self) -> &'static str {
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

    pub fn from_xml(text: &str) -> Self {
        Self::ALL
            .into_iter()
            .find(|align| align.xml() == text)
            .unwrap_or(Self::General)
    }

    pub fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|align| *align == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(0)
    }

    pub fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::General)
    }
}

/// Vertical alignment; the BIFF numbering.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum VAlign {
    Top,
    Center,
    #[default]
    Bottom,
    Justify,
    Distributed,
}

impl VAlign {
    pub const ALL: [Self; 5] = [
        Self::Top,
        Self::Center,
        Self::Bottom,
        Self::Justify,
        Self::Distributed,
    ];

    pub const fn xml(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
            Self::Justify => "justify",
            Self::Distributed => "distributed",
        }
    }

    pub fn from_xml(text: &str) -> Self {
        Self::ALL
            .into_iter()
            .find(|align| align.xml() == text)
            .unwrap_or(Self::Bottom)
    }

    pub fn code(self) -> u8 {
        Self::ALL
            .iter()
            .position(|align| *align == self)
            .and_then(|index| u8::try_from(index).ok())
            .unwrap_or(2)
    }

    pub fn from_code(code: u32) -> Self {
        usize::try_from(code)
            .ok()
            .and_then(|index| Self::ALL.get(index).copied())
            .unwrap_or(Self::Bottom)
    }
}

/// Cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Alignment {
    pub horizontal: HAlign,
    pub vertical: VAlign,
    pub wrap: bool,
    pub shrink: bool,
    /// 0-90 counter-clockwise, 91-180 clockwise (90 + degrees), 255 stacked.
    pub rotation: u8,
    pub indent: u8,
    /// 0 context, 1 left-to-right, 2 right-to-left.
    pub reading_order: u8,
}

/// A cell format (XF).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Xf {
    pub font: u32,
    pub number_format: u16,
    pub fill: u32,
    pub border: u32,
    pub alignment: Alignment,
    pub locked: bool,
    pub hidden: bool,
    pub quote_prefix: bool,
    /// The named-style XF this format inherits from (index into
    /// [`Styles::style_xfs`]); `None` on a style XF itself.
    pub parent: Option<u32>,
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
pub struct CellStyle {
    pub name: String,
    /// Index into [`Styles::style_xfs`].
    pub xf: u32,
    /// Built-in style id and outline level, for built-in styles.
    pub builtin: Option<(u8, u8)>,
    pub hidden: bool,
}

/// The style tables of a workbook.
#[derive(Debug, Clone, PartialEq)]
pub struct Styles {
    pub fonts: Vec<Font>,
    /// Custom number formats by id (built-in ids need no entry).
    pub number_formats: Vec<(u16, String)>,
    pub fills: Vec<Fill>,
    pub borders: Vec<Border>,
    /// Named-style formats.
    pub style_xfs: Vec<Xf>,
    /// Cell formats; cells refer to these.
    pub cell_xfs: Vec<Xf>,
    pub cell_styles: Vec<CellStyle>,
    /// Differential formats of conditional formatting.
    pub dxfs: Vec<Dxf>,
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
    pub fn number_format_code(&self, id: u16) -> Option<String> {
        self.number_formats
            .iter()
            .find(|(held, _)| *held == id)
            .map(|(_, code)| code.clone())
            .or_else(|| super::numfmt::builtin(id).map(str::to_owned))
    }
}

/// A differential format.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub struct Dxf {
    pub font_color: Option<Color>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strike: Option<bool>,
    pub underline: Option<Underline>,
    pub fill: Option<Fill>,
    pub border: Option<Border>,
    pub number_format: Option<(u16, String)>,
}

/// A formatting run of rich text.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Run {
    /// First UTF-16 code unit the run covers.
    pub start: u32,
    /// Index into [`Styles::fonts`].
    pub font: u32,
}

/// Phonetic guide text of a string.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Phonetic {
    pub text: String,
    /// `(base start, base end, phonetic start, phonetic end)` in UTF-16 units.
    pub runs: Vec<(u32, u32, u32, u32)>,
    pub font: u32,
}

/// A string value, possibly with formatting runs and phonetic text.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub struct RichText {
    pub text: String,
    pub runs: Vec<Run>,
    pub phonetic: Option<Phonetic>,
}

impl RichText {
    pub fn plain(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            runs: Vec::new(),
            phonetic: None,
        }
    }
}

/// A cell value (for a formula cell, its cached result).
#[derive(Debug, Clone, PartialEq, Default)]
pub enum Value {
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
pub enum FormulaKind {
    Normal,
    /// An array formula entered over `range`, anchored at its first cell.
    Array(Range),
}

/// A cell formula.
#[derive(Debug, Clone, PartialEq)]
pub struct Formula {
    pub expr: Expr,
    pub kind: FormulaKind,
}

/// One stored cell.
#[derive(Debug, Clone, PartialEq)]
pub struct Cell {
    pub row: u32,
    pub column: u32,
    /// Index into [`Styles::cell_xfs`].
    pub xf: u32,
    pub value: Value,
    pub formula: Option<Box<Formula>>,
}

/// Row properties.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct RowInfo {
    /// Height in twentieths of a point, when custom.
    pub height: Option<u16>,
    pub hidden: bool,
    pub outline: u8,
    pub collapsed: bool,
    /// Row format, index into [`Styles::cell_xfs`].
    pub xf: Option<u32>,
}

/// Properties of a span of columns.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColumnInfo {
    pub first: u32,
    pub last: u32,
    /// Width in characters of the default font's digit.
    pub width: Option<f64>,
    pub hidden: bool,
    pub outline: u8,
    pub collapsed: bool,
    pub xf: Option<u32>,
}

/// Sheet visibility.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Visibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

/// Sheet kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SheetKind {
    #[default]
    Worksheet,
    Chart,
    Macro,
    Dialog,
}

/// The pane layout of a sheet view.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Pane {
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
pub struct SheetView {
    pub selected: bool,
    pub gridlines: bool,
    pub headers: bool,
    pub zeros: bool,
    pub right_to_left: bool,
    pub formulas: bool,
    pub page_layout_break: bool,
    pub zoom: Option<u16>,
    pub top_row: u32,
    pub left_column: u32,
    pub pane: Option<Pane>,
    pub active_cell: Option<(u32, u32)>,
    pub selection: Vec<Range>,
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
pub struct Hyperlink {
    pub range: Range,
    /// An external target (URL, file or mail address).
    pub target: Option<String>,
    /// A location inside the workbook, or the fragment of the target.
    pub location: Option<String>,
    pub display: Option<String>,
    pub tooltip: Option<String>,
}

/// A cell note.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Comment {
    pub row: u32,
    pub column: u32,
    pub author: String,
    pub text: String,
    pub visible: bool,
}

/// Page setup and print settings.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct PageSetup {
    pub paper_size: Option<u16>,
    pub scale: Option<u16>,
    pub fit_width: Option<u16>,
    pub fit_height: Option<u16>,
    pub landscape: Option<bool>,
    /// Margins in inches: left, right, top, bottom, header, footer.
    pub margins: Option<[f64; 6]>,
    pub center_horizontally: bool,
    pub center_vertically: bool,
    pub print_gridlines: bool,
    pub print_headings: bool,
    pub header: Option<String>,
    pub footer: Option<String>,
    pub fit_to_page: bool,
    /// Rows after which a manual break sits (break before row `n`).
    pub row_breaks: Vec<u32>,
    pub column_breaks: Vec<u32>,
}

/// A comparison operator of data validation and conditional formatting,
/// in the BIFF8 data-validation order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum CompareOp {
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
    pub const ALL: [Self; 8] = [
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
    pub fn from_code(code: u8) -> Self {
        Self::ALL
            .get(usize::from(code))
            .copied()
            .unwrap_or(Self::Between)
    }

    pub const fn xml(self) -> &'static str {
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

    pub fn from_xml(text: &str) -> Option<Self> {
        Self::ALL.into_iter().find(|op| op.xml() == text)
    }
}

/// The kind of value a data validation admits, in BIFF8 and
/// SpreadsheetML order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum DvKind {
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
    pub const ALL: [Self; 8] = [
        Self::Any,
        Self::Whole,
        Self::Decimal,
        Self::List,
        Self::Date,
        Self::Time,
        Self::TextLength,
        Self::Custom,
    ];

    pub fn from_code(code: u8) -> Self {
        Self::ALL
            .get(usize::from(code))
            .copied()
            .unwrap_or(Self::Any)
    }

    pub const fn xml(self) -> &'static str {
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
pub struct Validation {
    pub ranges: Vec<Range>,
    pub kind: DvKind,
    pub operator: CompareOp,
    /// 0 stop, 1 warning, 2 information.
    pub error_style: u8,
    pub allow_blank: bool,
    pub show_dropdown: bool,
    pub show_input: bool,
    pub show_error: bool,
    pub prompt_title: Option<String>,
    pub prompt: Option<String>,
    pub error_title: Option<String>,
    pub error: Option<String>,
    /// For an explicit list, a text constant with comma-separated items.
    pub formula1: Option<Expr>,
    pub formula2: Option<Expr>,
}

/// Visual rules representable by core SpreadsheetML or the x14 extension.
#[derive(Debug, Clone, PartialEq)]
pub enum VisualRule {
    /// Color ramp and its thresholds.
    ColorScale(crate::conditional_formatting::ColorScale),
    /// Data-bar limits, direction and color.
    DataBar(crate::conditional_formatting::DataBar),
    /// Icon family and its thresholds.
    IconSet(crate::conditional_formatting::Icons<crate::conditional_formatting::IconSet>),
}

/// The test of a conditional-format rule.
#[derive(Debug, Clone, PartialEq)]
pub enum CfRule {
    /// A visual comparison of the values in a range.
    Visual(VisualRule),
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
pub struct ConditionalFormat {
    pub ranges: Vec<Range>,
    pub rule: CfRule,
    pub style: Dxf,
    pub stop_if_true: bool,
}

/// Sheet protection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SheetProtection {
    pub protected: bool,
    pub objects: bool,
    pub scenarios: bool,
    pub password_hash: Option<u16>,
}

/// A worksheet, chart sheet or macro sheet.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Sheet {
    /// Drawing objects in stacking order.
    pub drawings: Vec<super::drawing::Drawing>,
    pub name: String,
    pub kind: SheetKind,
    pub visibility: Visibility,
    /// VBA document-module code name, when publishing a macro-enabled workbook.
    pub code_name: Option<String>,
    pub tab_color: Option<Color>,
    /// Cells sorted by row, then column.
    pub cells: Vec<Cell>,
    pub rows: std::collections::BTreeMap<u32, RowInfo>,
    pub columns: Vec<ColumnInfo>,
    pub merges: Vec<Range>,
    /// Default row height in twentieths of a point.
    pub default_row_height: Option<u16>,
    /// Default column width in characters.
    pub default_column_width: Option<f64>,
    pub outline_below: bool,
    pub outline_right: bool,
    pub view: SheetView,
    pub hyperlinks: Vec<Hyperlink>,
    pub comments: Vec<Comment>,
    pub page_setup: PageSetup,
    pub protection: SheetProtection,
    pub autofilter: Option<Range>,
    pub validations: Vec<Validation>,
    pub conditional_formats: Vec<ConditionalFormat>,
}

impl Sheet {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            outline_below: true,
            outline_right: true,
            ..Self::default()
        }
    }

    /// Sorts cells into row-major order and keeps the last of duplicates.
    pub fn normalize(&mut self) {
        let key = |cell: &Cell| (cell.row, cell.column);
        if self
            .cells
            .is_sorted_by(|left, right| key(left) < key(right))
        {
            return;
        }
        self.cells.sort_by_key(key);
        self.cells.dedup_by(|later, earlier| {
            let duplicate = key(later) == key(earlier);
            if duplicate {
                std::mem::swap(later, earlier);
            }
            duplicate
        });
    }

    /// The used range of the cells, if any.
    pub fn extent(&self) -> Option<Range> {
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
pub enum NameScope {
    Workbook,
    /// A sheet, by index into [`Workbook::sheets`].
    Sheet(usize),
}

/// A defined name.
#[derive(Debug, Clone, PartialEq)]
pub struct DefinedName {
    /// The name; built-in names use their bare BIFF names (`Print_Area`),
    /// not the `_xlnm.` prefix.
    pub name: String,
    pub builtin: Option<BuiltinName>,
    pub scope: NameScope,
    pub hidden: bool,
    /// A function or command name (macro).
    pub function: bool,
    pub comment: Option<String>,
    /// `None` when the source formula could not be read.
    pub formula: Option<Expr>,
}

/// A built-in defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum BuiltinName {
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
    pub const ALL: [Self; 14] = [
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

    /// The bare name, as BIFF8 shows it and SpreadsheetML prefixes with
    /// `_xlnm.`.
    pub const fn name(self) -> &'static str {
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

    pub fn from_name(name: &str) -> Option<Self> {
        let bare = name.strip_prefix("_xlnm.").unwrap_or(name);
        Self::ALL
            .into_iter()
            .find(|builtin| builtin.name().eq_ignore_ascii_case(bare))
    }
}

/// An external workbook formulas refer to.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ExternalBook {
    /// The target path or URL.
    pub target: String,
    pub sheets: Vec<String>,
    /// Names defined in the external book that formulas use.
    pub names: Vec<String>,
}

/// Workbook protection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct WorkbookProtection {
    pub structure: bool,
    pub windows: bool,
    pub password_hash: Option<u16>,
}

/// A workbook.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Workbook {
    pub sheets: Vec<Sheet>,
    pub active_sheet: usize,
    pub first_visible_sheet: usize,
    pub date1904: bool,
    /// VBA workbook module code name.
    pub code_name: Option<String>,
    /// Standalone MS-OVBA storage for macro-enabled publication.
    pub vba_project: Option<std::sync::Arc<Vec<u8>>>,
    pub names: Vec<DefinedName>,
    pub styles: Styles,
    pub strings: Vec<RichText>,
    pub external_books: Vec<ExternalBook>,
    pub properties: litchi_core::Metadata,
    pub protection: WorkbookProtection,
    /// The 56 colours of the BIFF8 palette (indices 8..=63), when the
    /// source customized them.
    pub palette: Option<Vec<RGBColor>>,
    /// The 12 theme colours (dk1, lt1, dk2, lt2, accent1-6, hlink,
    /// folHlink), when the source has a theme.
    pub theme_colors: Option<Vec<RGBColor>>,
}

impl Workbook {}
