//! The typed input of the from-scratch workbook writer.
//!
//! Coordinates are zero-based. Cells, rows and columns refer to formats by
//! index into [`Styles`]; text values carry their own [`RichText`].

use litchi_core::RGBColor;
use litchi_sheet::formula::{ErrorValue, Expr};

/// A rectangular range, inclusive, in zero-based coordinates.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub struct Range {
    /// First row.
    pub first_row: u32,
    /// First column.
    pub first_column: u32,
    /// Last row.
    pub last_row: u32,
    /// Last column.
    pub last_column: u32,
}

impl Range {
    /// The range between two corners.
    #[must_use]
    pub const fn new(first_row: u32, first_column: u32, last_row: u32, last_column: u32) -> Self {
        Self {
            first_row,
            first_column,
            last_row,
            last_column,
        }
    }

    /// The range of one cell.
    #[must_use]
    pub const fn cell(row: u32, column: u32) -> Self {
        Self::new(row, column, row, column)
    }

    /// Whether the range contains the cell.
    #[must_use]
    pub const fn contains(&self, row: u32, column: u32) -> bool {
        row >= self.first_row
            && row <= self.last_row
            && column >= self.first_column
            && column <= self.last_column
    }
}

/// A colour as a format refers to it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Color {
    /// The application's automatic colour.
    #[default]
    Auto,
    /// An entry of the indexed palette (8..=63 for the 56 palette colours;
    /// 0..=7 name the same fixed colours as 8..=15).
    Indexed(u16),
    /// An explicit colour, written as the nearest palette entry.
    Rgb(RGBColor),
}

/// The underline of a font.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Underline {
    /// No underline.
    #[default]
    None,
    /// A single line.
    Single,
    /// A double line.
    Double,
    /// A single accounting line.
    SingleAccounting,
    /// A double accounting line.
    DoubleAccounting,
}

impl Underline {
    const fn code(self) -> u8 {
        match self {
            Self::None => 0x00,
            Self::Single => 0x01,
            Self::Double => 0x02,
            Self::SingleAccounting => 0x21,
            Self::DoubleAccounting => 0x22,
        }
    }
}

pub(super) const fn underline_code(underline: Underline) -> u8 {
    underline.code()
}

/// The vertical position of a font.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Script {
    /// On the baseline.
    #[default]
    Baseline,
    /// Raised.
    Superscript,
    /// Lowered.
    Subscript,
}

/// A font.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Font {
    /// The face name; at most 255 characters are written.
    pub name: String,
    /// Height in twentieths of a point; at least 20 is written.
    pub height: u16,
    /// Bold weight.
    pub bold: bool,
    /// Italic.
    pub italic: bool,
    /// Struck through.
    pub strike: bool,
    /// Outlined (Macintosh).
    pub outline: bool,
    /// Shadowed (Macintosh).
    pub shadow: bool,
    /// Underline style.
    pub underline: Underline,
    /// Vertical position.
    pub script: Script,
    /// Colour.
    pub color: Color,
    /// The font family (`bFamily`).
    pub family: u8,
    /// The character set (`bCharSet`).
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

/// A fill pattern, in BIFF8 `fls` order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[allow(missing_docs, reason = "the variants name the Excel fill patterns")]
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
    /// The BIFF8 `fls` code.
    #[must_use]
    pub const fn code(self) -> u8 {
        self as u8
    }
}

/// A fill.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub struct Fill {
    /// The pattern.
    pub pattern: Pattern,
    /// The pattern (foreground) colour.
    pub foreground: Color,
    /// The background colour.
    pub background: Color,
}

/// A border line style, in BIFF8 order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[allow(missing_docs, reason = "the variants name the Excel border styles")]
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
    /// The BIFF8 line-style code.
    #[must_use]
    pub const fn code(self) -> u8 {
        self as u8
    }
}

/// One border line.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Line {
    /// Line style.
    pub style: LineStyle,
    /// Line colour.
    pub color: Color,
}

/// The borders of a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Border {
    /// Left edge.
    pub left: Line,
    /// Right edge.
    pub right: Line,
    /// Top edge.
    pub top: Line,
    /// Bottom edge.
    pub bottom: Line,
    /// Diagonal line(s).
    pub diagonal: Line,
    /// Whether the diagonal runs bottom-left to top-right.
    pub diagonal_up: bool,
    /// Whether the diagonal runs top-left to bottom-right.
    pub diagonal_down: bool,
}

/// Horizontal alignment, in BIFF8 order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[allow(missing_docs, reason = "the variants name the Excel alignments")]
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

/// Vertical alignment, in BIFF8 order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[allow(missing_docs, reason = "the variants name the Excel alignments")]
pub enum VAlign {
    Top,
    Center,
    #[default]
    Bottom,
    Justify,
    Distributed,
}

/// The reading order of cell text.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum ReadingOrder {
    /// From the content.
    #[default]
    Context,
    /// Left to right.
    LeftToRight,
    /// Right to left.
    RightToLeft,
}

/// Cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Alignment {
    /// Horizontal alignment.
    pub horizontal: HAlign,
    /// Vertical alignment.
    pub vertical: VAlign,
    /// Wrap text.
    pub wrap: bool,
    /// Shrink to fit.
    pub shrink: bool,
    /// Rotation (`trot`): 0-90 counter-clockwise degrees, 91-180 clockwise
    /// (90 + degrees), 255 stacked.
    pub rotation: u8,
    /// Indent level; at most 15 is written.
    pub indent: u8,
    /// Reading order.
    pub reading_order: ReadingOrder,
}

/// A cell format (XF).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Xf {
    /// Index into [`Styles::fonts`].
    pub font: u32,
    /// Number-format id (built-in or one of [`Styles::number_formats`]).
    pub number_format: u16,
    /// Index into [`Styles::fills`].
    pub fill: u32,
    /// Index into [`Styles::borders`].
    pub border: u32,
    /// Alignment.
    pub alignment: Alignment,
    /// Locked when the sheet is protected.
    pub locked: bool,
    /// Formula hidden when the sheet is protected.
    pub hidden: bool,
    /// Text entered with a leading apostrophe.
    pub quote_prefix: bool,
    /// The style format this cell format inherits from (index into
    /// [`Styles::style_xfs`]); ignored on a style format.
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

/// What a named cell style is.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum CellStyleKind {
    /// A built-in style by identifier and, for `RowLevel_n` and
    /// `ColLevel_n`, outline level.
    BuiltIn {
        /// The built-in style identifier (0 is Normal).
        id: u8,
        /// The zero-based outline level of styles 1 and 2.
        outline_level: u8,
    },
    /// A user-defined style; at most 255 characters of the name are written.
    User(String),
}

/// A named cell style.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct CellStyle {
    /// Index into [`Styles::style_xfs`].
    pub xf: u32,
    /// Built-in or user-defined.
    pub kind: CellStyleKind,
}

/// The format tables of a workbook.
#[derive(Debug, Clone, PartialEq)]
pub struct Styles {
    /// Fonts; BIFF8 keeps at most 510.
    pub fonts: Vec<Font>,
    /// Custom number formats by id; BIFF8 keeps at most 200 custom formats.
    pub number_formats: Vec<(u16, String)>,
    /// Fills.
    pub fills: Vec<Fill>,
    /// Borders.
    pub borders: Vec<Border>,
    /// Named-style formats.
    pub style_xfs: Vec<Xf>,
    /// Cell formats; cells refer to these. With the style formats, BIFF8
    /// keeps at most 4,050.
    pub cell_xfs: Vec<Xf>,
    /// Named cell styles.
    pub cell_styles: Vec<CellStyle>,
}

impl Default for Styles {
    fn default() -> Self {
        Self {
            fonts: vec![Font::default()],
            number_formats: Vec::new(),
            fills: vec![Fill::default()],
            borders: vec![Border::default()],
            style_xfs: vec![Xf {
                parent: None,
                ..Xf::default()
            }],
            cell_xfs: vec![Xf::default()],
            cell_styles: vec![CellStyle {
                xf: 0,
                kind: CellStyleKind::BuiltIn {
                    id: 0,
                    outline_level: 0xFF,
                },
            }],
        }
    }
}

/// A formatting run of rich text.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Run {
    /// First UTF-16 code unit the run covers.
    pub start: u32,
    /// Index into [`Styles::fonts`].
    pub font: u32,
}

/// A string value with optional formatting runs.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub struct RichText {
    /// The text; at most 32,767 UTF-16 code units are written.
    pub text: String,
    /// Formatting runs, by starting position.
    pub runs: Vec<Run>,
}

impl RichText {
    /// Text without runs.
    #[must_use]
    pub fn plain(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            runs: Vec::new(),
        }
    }
}

/// A cell value; for a formula cell, its cached result.
#[derive(Debug, Clone, PartialEq, Default)]
pub enum Value {
    /// No value.
    #[default]
    Blank,
    /// A number.
    Number(f64),
    /// Text.
    Text(RichText),
    /// A logical value.
    Bool(bool),
    /// An error; errors BIFF8 lacks are written as `#N/A`.
    Error(ErrorValue),
}

/// How a formula owns its cells.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaKind {
    /// An ordinary cell formula.
    Normal,
    /// An array formula over the range, entered at its first cell; the
    /// other cells of the range hold only their cached values.
    Array(Range),
}

/// A cell formula as an expression tree.
#[derive(Debug, Clone, PartialEq)]
pub struct Formula {
    /// The expression.
    pub expr: Expr,
    /// Normal or array.
    pub kind: FormulaKind,
}

impl Formula {
    /// An ordinary formula from SpreadsheetML formula text (`SUM(A1:A3)`,
    /// with or without the leading `=`).
    ///
    /// # Errors
    ///
    /// Returns the parse error when the text is not a formula.
    pub fn parse(text: &str) -> Result<Self, litchi_sheet::formula::text::ParseError> {
        Ok(Self {
            expr: litchi_sheet::formula::text::parse(text)?,
            kind: FormulaKind::Normal,
        })
    }
}

/// One stored cell.
#[derive(Debug, Clone, PartialEq)]
pub struct Cell {
    /// Row.
    pub row: u32,
    /// Column.
    pub column: u32,
    /// Index into [`Styles::cell_xfs`].
    pub xf: u32,
    /// The value, or the cached result of the formula.
    pub value: Value,
    /// The formula, if any.
    pub formula: Option<Box<Formula>>,
}

/// Row properties.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct RowInfo {
    /// Height in twentieths of a point, when custom.
    pub height: Option<u16>,
    /// Hidden.
    pub hidden: bool,
    /// Outline level; at most 7 is written.
    pub outline: u8,
    /// The outline group below (or above) is collapsed.
    pub collapsed: bool,
    /// Row format, index into [`Styles::cell_xfs`].
    pub xf: Option<u32>,
}

/// Properties of a span of columns.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColumnInfo {
    /// First column.
    pub first: u32,
    /// Last column.
    pub last: u32,
    /// Width in characters of the default font's digit.
    pub width: Option<f64>,
    /// Hidden.
    pub hidden: bool,
    /// Outline level; at most 7 is written.
    pub outline: u8,
    /// The outline group is collapsed.
    pub collapsed: bool,
    /// Column format, index into [`Styles::cell_xfs`].
    pub xf: Option<u32>,
}

/// Sheet visibility.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Visibility {
    /// Visible.
    #[default]
    Visible,
    /// Hidden; the user can unhide it.
    Hidden,
    /// Hidden; only code can unhide it.
    VeryHidden,
}

/// The pane layout of a sheet view.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Pane {
    /// Frozen rows and columns, with the top-left cell of the bottom-right
    /// pane.
    Frozen {
        /// Frozen rows.
        rows: u32,
        /// Frozen columns.
        columns: u32,
        /// First visible row of the lower pane.
        top_row: u32,
        /// First visible column of the right pane.
        left_column: u32,
    },
    /// Split panes; positions in twentieths of a point.
    Split {
        /// Horizontal split position.
        x: f64,
        /// Vertical split position.
        y: f64,
        /// First visible row of the lower pane.
        top_row: u32,
        /// First visible column of the right pane.
        left_column: u32,
    },
}

/// The view settings of a sheet.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetView {
    /// The tab is selected.
    pub selected: bool,
    /// Gridlines shown.
    pub gridlines: bool,
    /// Row and column headers shown.
    pub headers: bool,
    /// Zero values shown.
    pub zeros: bool,
    /// Columns run right to left.
    pub right_to_left: bool,
    /// Formulas shown instead of values.
    pub formulas: bool,
    /// Page-break preview.
    pub page_layout_break: bool,
    /// Zoom in percent.
    pub zoom: Option<u16>,
    /// First visible row.
    pub top_row: u32,
    /// First visible column.
    pub left_column: u32,
    /// Frozen or split panes.
    pub pane: Option<Pane>,
    /// The active cell.
    pub active_cell: Option<(u32, u32)>,
    /// The selected ranges; at most 1,000 are written.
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

/// Page orientation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Orientation {
    /// Portrait.
    Portrait,
    /// Landscape.
    Landscape,
}

/// Page margins in inches.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Margins {
    /// Left margin.
    pub left: f64,
    /// Right margin.
    pub right: f64,
    /// Top margin.
    pub top: f64,
    /// Bottom margin.
    pub bottom: f64,
    /// Header margin.
    pub header: f64,
    /// Footer margin.
    pub footer: f64,
}

/// Page setup and print settings.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct PageSetup {
    /// Paper size code.
    pub paper_size: Option<u16>,
    /// Scale in percent.
    pub scale: Option<u16>,
    /// Pages wide when fitting.
    pub fit_width: Option<u16>,
    /// Pages tall when fitting.
    pub fit_height: Option<u16>,
    /// Orientation, when set.
    pub orientation: Option<Orientation>,
    /// Margins; the printer settings (`SETUP`) are written with them.
    pub margins: Option<Margins>,
    /// Centered horizontally.
    pub center_horizontally: bool,
    /// Centered vertically.
    pub center_vertically: bool,
    /// Gridlines printed.
    pub print_gridlines: bool,
    /// Row and column headings printed.
    pub print_headings: bool,
    /// Header text; at most 255 characters are written.
    pub header: Option<String>,
    /// Footer text; at most 255 characters are written.
    pub footer: Option<String>,
    /// Fit to pages instead of scaling.
    pub fit_to_page: bool,
    /// Rows before which a manual page break sits.
    pub row_breaks: Vec<u32>,
    /// Columns before which a manual page break sits.
    pub column_breaks: Vec<u32>,
}

/// Sheet protection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SheetProtection {
    /// The sheet is protected.
    pub protected: bool,
    /// Objects are protected.
    pub objects: bool,
    /// Scenarios are protected.
    pub scenarios: bool,
    /// The legacy password verifier.
    pub password_hash: Option<u16>,
}

/// A hyperlink.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Hyperlink {
    /// The cells it covers.
    pub range: Range,
    /// An external target (URL, file or mail address).
    pub target: Option<String>,
    /// A location inside the workbook, or the fragment of the target.
    pub location: Option<String>,
    /// Display text.
    pub display: Option<String>,
    /// Tooltip.
    pub tooltip: Option<String>,
}

/// A cell note.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Note {
    /// Row.
    pub row: u32,
    /// Column.
    pub column: u32,
    /// Author; at most 54 characters are written.
    pub author: String,
    /// Text.
    pub text: String,
}

/// A comparison operator of data validation and conditional formatting.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[allow(missing_docs, reason = "the variants name the comparison")]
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

/// The kind of value a data validation admits.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[allow(missing_docs, reason = "the variants name the validation type")]
pub enum ValidationKind {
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

/// How a data-validation error alert stops the user.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum ErrorStyle {
    /// The entry is refused.
    #[default]
    Stop,
    /// The user may keep the entry after a warning.
    Warning,
    /// The user is informed.
    Information,
}

/// A data validation.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Validation {
    /// The validated ranges.
    pub ranges: Vec<Range>,
    /// The admitted kind of value.
    pub kind: ValidationKind,
    /// The comparison.
    pub operator: CompareOp,
    /// The error alert style.
    pub error_style: ErrorStyle,
    /// Blank cells pass.
    pub allow_blank: bool,
    /// A list shows its drop-down.
    pub show_dropdown: bool,
    /// The input prompt is shown.
    pub show_input: bool,
    /// The error alert is shown.
    pub show_error: bool,
    /// Prompt title.
    pub prompt_title: Option<String>,
    /// Prompt text.
    pub prompt: Option<String>,
    /// Error title.
    pub error_title: Option<String>,
    /// Error text.
    pub error: Option<String>,
    /// The first formula; for an explicit list, a text constant with
    /// comma-separated items.
    pub formula1: Option<Expr>,
    /// The second formula of `Between` and `NotBetween`.
    pub formula2: Option<Expr>,
}

/// The test of a conditional-format rule.
#[derive(Debug, Clone, PartialEq)]
pub enum FormatRule {
    /// Compares the cell value with one or two formulas.
    CellIs {
        /// The comparison.
        operator: CompareOp,
        /// The formulas.
        formulas: Vec<Expr>,
    },
    /// A formula that is true for formatted cells.
    Expression(Expr),
    /// The top or bottom values.
    Top {
        /// Top (or bottom) values.
        top: bool,
        /// `rank` is a percentage.
        percent: bool,
        /// How many values (or what percentage).
        rank: u16,
    },
    /// An icon for each band of values.
    IconSet {
        /// The BIFF8 icon set, 0 (three arrows) to 16 (five quarters).
        set: u8,
        /// The lower bound of each icon, lowest first.
        thresholds: Vec<IconThreshold>,
        /// The icons are in reverse order.
        reverse: bool,
        /// The cell value is shown beside the icon.
        show_value: bool,
    },
}

/// The lower bound of one icon.
#[derive(Debug, Clone, PartialEq)]
pub struct IconThreshold {
    /// The BIFF8 kind: 1 number, 4 percent, 5 percentile, 7 formula.
    pub kind: u8,
    /// The number, unless a formula supplies the bound.
    pub number: Option<f64>,
    /// The formula of kind 7.
    pub formula: Option<Expr>,
    /// The bound itself belongs to the icon.
    pub inclusive: bool,
}

/// The differential format of a conditional-format rule.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct FormatStyle {
    /// Font colour.
    pub font_color: Option<Color>,
    /// Bold.
    pub bold: Option<bool>,
    /// Italic.
    pub italic: Option<bool>,
    /// Struck through.
    pub strike: Option<bool>,
    /// Underline.
    pub underline: Option<Underline>,
    /// Solid fill colour.
    pub fill: Option<Color>,
}

/// A conditional-format rule over its ranges.
#[derive(Debug, Clone, PartialEq)]
pub struct ConditionalFormat {
    /// The formatted ranges.
    pub ranges: Vec<Range>,
    /// The test.
    pub rule: FormatRule,
    /// The format applied.
    pub style: FormatStyle,
    /// Later rules are not evaluated when this one applies.
    pub stop_if_true: bool,
}

/// A worksheet.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Sheet {
    /// The name; at most 31 characters, unique case-insensitively.
    pub name: String,
    /// Visibility.
    pub visibility: Visibility,
    /// Tab colour.
    pub tab_color: Option<Color>,
    /// Cells sorted by row, then column.
    pub cells: Vec<Cell>,
    /// Row properties by row.
    pub rows: std::collections::BTreeMap<u32, RowInfo>,
    /// Column properties.
    pub columns: Vec<ColumnInfo>,
    /// Merged ranges.
    pub merges: Vec<Range>,
    /// Default row height in twentieths of a point.
    pub default_row_height: Option<u16>,
    /// Default column width in characters.
    pub default_column_width: Option<f64>,
    /// Outline summary rows below their detail.
    pub outline_below: bool,
    /// Outline summary columns right of their detail.
    pub outline_right: bool,
    /// View settings.
    pub view: SheetView,
    /// Hyperlinks.
    pub hyperlinks: Vec<Hyperlink>,
    /// Notes.
    pub notes: Vec<Note>,
    /// Page setup.
    pub page_setup: PageSetup,
    /// Protection.
    pub protection: SheetProtection,
    /// The auto-filter range.
    pub autofilter: Option<Range>,
    /// Data validations.
    pub validations: Vec<Validation>,
    /// Conditional formats.
    pub conditional_formats: Vec<ConditionalFormat>,
}

impl Sheet {
    /// An empty worksheet with Excel's default outline directions.
    #[must_use]
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            outline_below: true,
            outline_right: true,
            ..Self::default()
        }
    }
}

/// The scope of a defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum NameScope {
    /// The whole workbook.
    Workbook,
    /// One sheet, by index into [`Book::sheets`].
    Sheet(usize),
}

/// A defined name.
#[derive(Debug, Clone, PartialEq)]
pub struct DefinedName {
    /// The name; for a built-in name, ignored in favour of `builtin`.
    pub name: String,
    /// The built-in name this is.
    pub builtin: Option<crate::BuiltInName>,
    /// Scope.
    pub scope: NameScope,
    /// Hidden from the user.
    pub hidden: bool,
    /// A function or command name (macro).
    pub function: bool,
    /// The formula; `None` writes `#REF!`.
    pub formula: Option<Expr>,
}

/// An external workbook formulas refer to through
/// [`litchi_sheet::formula::SheetScope::External`].
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ExternalBook {
    /// The target path or URL.
    pub target: String,
    /// Its sheets.
    pub sheets: Vec<String>,
    /// Its names that formulas use.
    pub names: Vec<String>,
}

/// Workbook protection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct WorkbookProtection {
    /// The sheet structure is protected.
    pub structure: bool,
    /// The window layout is protected.
    pub windows: bool,
    /// The legacy password verifier.
    pub password_hash: Option<u16>,
}

/// A workbook to write.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Book {
    /// The worksheets.
    pub sheets: Vec<Sheet>,
    /// The active sheet.
    pub active_sheet: usize,
    /// The first visible tab.
    pub first_visible_sheet: usize,
    /// Dates count from 1904.
    pub date1904: bool,
    /// Defined names.
    pub names: Vec<DefinedName>,
    /// Format tables.
    pub styles: Styles,
    /// External workbooks, one-based in formulas.
    pub external_books: Vec<ExternalBook>,
    /// Document properties.
    pub properties: litchi_core::Metadata,
    /// Workbook protection.
    pub protection: WorkbookProtection,
    /// A custom palette of the 56 colours at indices 8..=63; `None` keeps
    /// the default palette.
    pub palette: Option<[RGBColor; 56]>,
}

impl Book {
    /// The index of the sheet named `name`, compared case-insensitively.
    #[must_use]
    pub fn sheet_index(&self, name: &str) -> Option<usize> {
        self.sheets
            .iter()
            .position(|sheet| sheet.name.eq_ignore_ascii_case(name))
    }
}
