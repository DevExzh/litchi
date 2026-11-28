//! The neutral word-processing model both converters pass through.
//!
//! A reader (`from_doc`, `from_docx`) lowers its source package into a
//! [`Document`] and records what the model cannot hold; a writer (`to_doc`,
//! `to_docx`) builds the target from it and records what the target cannot
//! hold. Lengths keep the integer units both formats share: twips for
//! indents, spacing, widths and page geometry, half-points for font sizes,
//! eighths of a point for border widths and EMUs for drawing extents.

use litchi_core::{Metadata, RGBColor};

/// A whole document.
#[derive(Debug, Clone, Default)]
pub struct Document {
    pub metadata: Metadata,
    /// Document-wide run and paragraph defaults.
    pub defaults: Defaults,
    pub styles: Vec<Style>,
    pub numbering: Numbering,
    /// The main story, in order.
    pub body: Vec<Block>,
    /// The sections, in order. Each ends after `Section::end` body blocks;
    /// the last one ends with the body.
    pub sections: Vec<Section>,
    pub footnotes: Vec<Note>,
    pub endnotes: Vec<Note>,
    pub comments: Vec<Comment>,
    pub images: Vec<ImageData>,
    pub settings: Settings,
}

/// Document-wide defaults.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Defaults {
    pub run: RunProps,
    pub paragraph: ParaProps,
}

/// Document settings both formats carry.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Settings {
    /// Distinct even and odd page headers and footers.
    pub even_and_odd_headers: bool,
    /// Default tab stop interval in twips.
    pub default_tab_stop: Option<u16>,
    /// Editing restriction.
    pub protection: Option<Protection>,
    /// Whether revisions are being tracked.
    pub track_revisions: bool,
}

/// An editing restriction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Protection {
    ReadOnly,
    Comments,
    TrackedChanges,
    Forms,
}

/// A block of a story.
#[derive(Debug, Clone, PartialEq)]
#[allow(
    clippy::large_enum_variant,
    reason = "blocks are built once and moved rarely; boxing would complicate every match"
)]
pub enum Block {
    Paragraph(Paragraph),
    Table(Table),
}

/// A paragraph.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Paragraph {
    pub props: ParaProps,
    /// The formatting of the paragraph mark.
    pub mark: RunProps,
    pub inlines: Vec<Inline>,
}

/// One inline item of a paragraph.
#[derive(Debug, Clone, PartialEq)]
pub enum Inline {
    /// Text without control characters.
    Text {
        text: String,
        props: RunProps,
    },
    /// A tab character.
    Tab(RunProps),
    /// A line, page or column break.
    Break {
        kind: BreakKind,
        props: RunProps,
    },
    /// A non-breaking hyphen.
    NoBreakHyphen(RunProps),
    /// An optional (soft) hyphen.
    SoftHyphen(RunProps),
    /// A symbol character drawn from a symbol font.
    Symbol {
        font: String,
        character: u16,
        props: RunProps,
    },
    /// The start of a complex field.
    FieldBegin(RunProps),
    /// Field instruction text.
    FieldCode {
        code: String,
        props: RunProps,
    },
    /// The separator between a field's code and its result.
    FieldSeparator(RunProps),
    /// The end of a complex field.
    FieldEnd(RunProps),
    BookmarkStart {
        id: u32,
        name: String,
    },
    BookmarkEnd {
        id: u32,
    },
    /// A footnote or endnote reference; `index` is into
    /// [`Document::footnotes`] or [`Document::endnotes`].
    NoteReference {
        kind: NoteKind,
        index: usize,
        props: RunProps,
    },
    /// The automatic number mark inside a note's own text.
    NoteMark {
        kind: NoteKind,
        props: RunProps,
    },
    /// A comment's range start, end and reference; `index` is into
    /// [`Document::comments`].
    CommentStart {
        index: usize,
    },
    CommentEnd {
        index: usize,
    },
    CommentReference {
        index: usize,
        props: RunProps,
    },
    /// A picture.
    Picture(Picture),
    /// An Office Math equation represented as LaTeX.
    ///
    /// The composition model keeps equations in a notation that both
    /// WordprocessingML and legacy Word writers can consume. Readers decode
    /// OMML or MTEF before constructing this value, and writers translate it
    /// to the target's native equation representation.
    Equation {
        latex: String,
        props: RunProps,
    },
    /// Text extracted from a drawing text box.
    TextBox {
        text: String,
        floating: Option<Floating>,
        props: RunProps,
    },
}

/// A break kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BreakKind {
    Line,
    Page,
    Column,
}

/// Footnote or endnote.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NoteKind {
    Footnote,
    Endnote,
}

/// A picture placed in a story.
#[derive(Debug, Clone, PartialEq)]
pub struct Picture {
    /// Index into [`Document::images`].
    pub image: usize,
    /// Displayed width and height in EMUs.
    pub width: i64,
    pub height: i64,
    /// `None` for an inline picture.
    pub floating: Option<Floating>,
    pub description: Option<String>,
    pub props: RunProps,
}

/// Placement of a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Floating {
    /// Offset from the horizontal reference in EMUs.
    pub x: i64,
    /// Offset from the vertical reference in EMUs.
    pub y: i64,
    pub horizontal_from: HorizontalFrom,
    pub vertical_from: VerticalFrom,
    pub wrap: Wrap,
    pub behind_text: bool,
}

/// Horizontal reference of a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum HorizontalFrom {
    Margin,
    Page,
    Column,
    Character,
}

/// Vertical reference of a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VerticalFrom {
    Margin,
    Page,
    Paragraph,
    Line,
}

/// Text wrapping around a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Wrap {
    None,
    Square,
    Tight,
    TopAndBottom,
    Through,
}

/// Picture bytes shared by every placement.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ImageData {
    pub bytes: Vec<u8>,
    pub kind: ImageKind,
}

/// Character formatting. `None` leaves a property to the style hierarchy.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct RunProps {
    /// Character style identifier (an index into [`Document::styles`]).
    pub style: Option<usize>,
    pub bold: Option<bool>,
    pub bold_cs: Option<bool>,
    pub italic: Option<bool>,
    pub italic_cs: Option<bool>,
    pub underline: Option<Underline>,
    pub underline_color: Option<RGBColor>,
    pub strike: Option<bool>,
    pub double_strike: Option<bool>,
    pub caps: Option<bool>,
    pub small_caps: Option<bool>,
    pub hidden: Option<bool>,
    pub outline: Option<bool>,
    pub shadow: Option<bool>,
    pub emboss: Option<bool>,
    pub imprint: Option<bool>,
    pub no_proof: Option<bool>,
    pub vertical: Option<VerticalAlign>,
    /// Baseline offset in half-points.
    pub position: Option<i16>,
    /// Size in half-points.
    pub size: Option<u16>,
    pub size_cs: Option<u16>,
    pub fonts: Fonts,
    /// `Some(None)` is automatic colour.
    pub color: Option<Option<RGBColor>>,
    pub highlight: Option<Highlight>,
    pub shading: Option<Shading>,
    pub border: Option<Border>,
    /// Character spacing in twips.
    pub spacing: Option<i16>,
    /// Minimum kerning size in half-points.
    pub kerning: Option<u16>,
    /// Horizontal scale in percent.
    pub scale: Option<u16>,
    pub language: Languages,
    pub right_to_left: Option<bool>,
    pub complex_script: Option<bool>,
    pub emphasis: Option<Emphasis>,
    pub special_vanish: Option<bool>,
    /// A tracked insertion or deletion of the run's content.
    pub revision: Option<Revision>,
}

/// A tracked change of run content.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Revision {
    pub kind: RevisionKind,
    pub author: String,
    pub date: Option<CommentDate>,
}

/// Inserted or deleted.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RevisionKind {
    Inserted,
    Deleted,
}

/// Font slots of a run.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Fonts {
    pub ascii: Option<String>,
    pub high_ansi: Option<String>,
    pub east_asia: Option<String>,
    pub complex_script: Option<String>,
    pub hint: Option<FontHint>,
}

impl Fonts {
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

/// Which font slot ambiguous characters use.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FontHint {
    Default,
    EastAsia,
    ComplexScript,
}

/// Language identifiers (Windows LCIDs) of a run.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Languages {
    pub latin: Option<u16>,
    pub east_asia: Option<u16>,
    pub bidi: Option<u16>,
}

impl Languages {
    pub fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// Underline kinds both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Underline {
    None,
    Single,
    Words,
    Double,
    Dotted,
    Thick,
    Dash,
    DotDash,
    DotDotDash,
    Wave,
    DottedHeavy,
    DashedHeavy,
    DashDotHeavy,
    DashDotDotHeavy,
    WavyHeavy,
    DashLong,
    WavyDouble,
    DashLongHeavy,
}

/// Superscript or subscript.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VerticalAlign {
    Baseline,
    Superscript,
    Subscript,
}

/// The sixteen highlight colours both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Highlight {
    None,
    Black,
    Blue,
    Cyan,
    Green,
    Magenta,
    Red,
    Yellow,
    White,
    DarkBlue,
    DarkCyan,
    DarkGreen,
    DarkMagenta,
    DarkRed,
    DarkYellow,
    DarkGray,
    LightGray,
}

/// East Asian emphasis marks.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Emphasis {
    None,
    Dot,
    Comma,
    Circle,
    UnderDot,
}

/// Paragraph formatting. `None` leaves a property to the style hierarchy.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ParaProps {
    /// Paragraph style (an index into [`Document::styles`]).
    pub style: Option<usize>,
    pub alignment: Option<Alignment>,
    /// Indents in twips; a negative first-line indent is a hanging indent.
    pub indent_left: Option<i32>,
    pub indent_right: Option<i32>,
    pub indent_first_line: Option<i32>,
    /// Indents in hundredths of a character.
    pub indent_left_chars: Option<i32>,
    pub indent_right_chars: Option<i32>,
    pub indent_first_line_chars: Option<i32>,
    /// Spacing in twips.
    pub space_before: Option<u16>,
    pub space_after: Option<u16>,
    /// Spacing in hundredths of a line.
    pub space_before_lines: Option<i16>,
    pub space_after_lines: Option<i16>,
    pub space_before_auto: Option<bool>,
    pub space_after_auto: Option<bool>,
    pub line_spacing: Option<LineSpacing>,
    pub keep_next: Option<bool>,
    pub keep_lines: Option<bool>,
    pub page_break_before: Option<bool>,
    pub widow_control: Option<bool>,
    pub contextual_spacing: Option<bool>,
    pub suppress_line_numbers: Option<bool>,
    pub suppress_auto_hyphens: Option<bool>,
    pub mirror_indents: Option<bool>,
    pub bidi: Option<bool>,
    pub kinsoku: Option<bool>,
    pub word_wrap: Option<bool>,
    pub overflow_punctuation: Option<bool>,
    pub top_line_punctuation: Option<bool>,
    pub auto_space_east_asian_latin: Option<bool>,
    pub auto_space_east_asian_numbers: Option<bool>,
    /// Outline level 0 through 8.
    pub outline_level: Option<u8>,
    /// Tab stops; `None` leaves them to the style.
    pub tabs: Vec<TabStop>,
    pub borders: ParagraphBorders,
    pub shading: Option<Shading>,
    pub numbering: Option<NumberingRef>,
}

/// Paragraph alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Alignment {
    Left,
    Center,
    Right,
    Justify,
    Distribute,
    JustifyLow,
    JustifyMedium,
    JustifyHigh,
    ThaiDistribute,
}

/// Line spacing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LineSpacing {
    /// A multiple of single spacing, in 240ths of a line.
    Auto(u16),
    /// At least this many twips.
    AtLeast(u16),
    /// Exactly this many twips.
    Exact(u16),
}

/// A tab stop.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TabStop {
    /// Position in twips.
    pub position: i32,
    pub alignment: TabAlignment,
    pub leader: TabLeader,
}

/// Tab alignment; `Clear` removes an inherited stop.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabAlignment {
    Left,
    Center,
    Right,
    Decimal,
    Bar,
    Clear,
}

/// Tab leader.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabLeader {
    None,
    Dot,
    Hyphen,
    Underscore,
    Heavy,
    MiddleDot,
}

/// Paragraph borders.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct ParagraphBorders {
    pub top: Option<Border>,
    pub left: Option<Border>,
    pub bottom: Option<Border>,
    pub right: Option<Border>,
    pub between: Option<Border>,
    pub bar: Option<Border>,
}

impl ParagraphBorders {
    pub fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// A border line.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Border {
    pub style: BorderStyle,
    /// Width in eighths of a point.
    pub width: u8,
    /// Space from the text in points.
    pub space: u8,
    /// `None` is automatic colour.
    pub color: Option<RGBColor>,
    pub shadow: bool,
}

/// Border line styles both formats share; the DOC `brcType` numbering.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BorderStyle {
    None,
    Single,
    Thick,
    Double,
    Hairline,
    Dotted,
    Dashed,
    DotDash,
    DotDotDash,
    Triple,
    ThinThickSmall,
    ThickThinSmall,
    ThinThickThinSmall,
    ThinThickMedium,
    ThickThinMedium,
    ThinThickThinMedium,
    ThinThickLarge,
    ThickThinLarge,
    ThinThickThinLarge,
    Wave,
    DoubleWave,
    DashSmallGap,
    DashDotStroked,
    ThreeDEmboss,
    ThreeDEngrave,
    Outset,
    Inset,
}

/// Background shading.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Shading {
    /// Pattern colour; `None` is automatic.
    pub color: Option<RGBColor>,
    /// Fill colour; `None` is automatic (no fill).
    pub fill: Option<RGBColor>,
    pub pattern: ShadingPattern,
}

/// A shading pattern by its DOC `ipat` code (0 clear, 1 solid, 2..=13 and
/// 35..=62 percentages, 14..=25 stripes and crosses). The OOXML `ST_Shd`
/// vocabulary names the same codes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ShadingPattern(pub u8);

/// A paragraph's list membership.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NumberingRef {
    /// Index into [`Numbering::instances`]; `None` removes inherited
    /// numbering.
    pub instance: Option<usize>,
    pub level: u8,
}

/// A table.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Table {
    pub props: TableProps,
    /// Grid column widths in twips.
    pub grid: Vec<i32>,
    pub rows: Vec<Row>,
}

/// Table-level formatting.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct TableProps {
    pub style: Option<usize>,
    pub width: Option<Width>,
    pub alignment: Option<TableAlignment>,
    /// Indent from the leading margin in twips.
    pub indent: Option<i32>,
    pub borders: TableBorders,
    /// Default cell margins in twips.
    pub cell_margins: CellMargins,
    pub cell_spacing: Option<i32>,
    pub fixed_layout: bool,
    pub bidi_visual: bool,
    pub shading: Option<Shading>,
}

/// A preferred width.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Width {
    Auto,
    /// Twips.
    Twips(i32),
    /// Fiftieths of a percent.
    Percent(i32),
}

/// Table alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TableAlignment {
    Left,
    Center,
    Right,
}

/// Table or cell borders.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct TableBorders {
    pub top: Option<Border>,
    pub left: Option<Border>,
    pub bottom: Option<Border>,
    pub right: Option<Border>,
    pub inside_horizontal: Option<Border>,
    pub inside_vertical: Option<Border>,
}

impl TableBorders {
    pub fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// Cell margins in twips.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct CellMargins {
    pub top: Option<i32>,
    pub left: Option<i32>,
    pub bottom: Option<i32>,
    pub right: Option<i32>,
}

impl CellMargins {
    pub fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// A table row.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Row {
    pub props: RowProps,
    pub cells: Vec<Cell>,
}

/// Row-level formatting.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct RowProps {
    pub height: Option<RowHeight>,
    pub header: bool,
    pub cant_split: bool,
}

/// A row height.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RowHeight {
    AtLeast(u16),
    Exact(u16),
}

/// A table cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Cell {
    pub props: CellProps,
    pub blocks: Vec<Block>,
}

/// Cell-level formatting.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct CellProps {
    /// Width in twips.
    pub width: Option<i32>,
    /// Grid columns spanned (1 when unset).
    pub grid_span: u16,
    pub vertical_merge: Option<VerticalMerge>,
    pub borders: TableBorders,
    pub shading: Option<Shading>,
    pub vertical_align: Option<CellVerticalAlign>,
    pub margins: CellMargins,
    pub no_wrap: bool,
    pub fit_text: bool,
    pub text_direction: Option<CellTextDirection>,
}

/// Vertical merge state.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VerticalMerge {
    Restart,
    Continue,
}

/// Vertical cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellVerticalAlign {
    Top,
    Center,
    Bottom,
}

/// Cell text flow.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellTextDirection {
    LeftToRightTopToBottom,
    TopToBottomRightToLeft,
    BottomToTopLeftToRight,
    LeftToRightTopToBottomRotated,
    TopToBottomRightToLeftRotated,
    TopToBottomLeftToRightRotated,
}

/// A named style.
#[derive(Debug, Clone, PartialEq)]
pub struct Style {
    /// The OOXML style identifier, unique in the document.
    pub id: String,
    /// The display name.
    pub name: String,
    pub kind: StyleKind,
    /// Parent style (index into [`Document::styles`]).
    pub based_on: Option<usize>,
    /// Style of the following paragraph.
    pub next: Option<usize>,
    pub linked: Option<usize>,
    /// The built-in identity, when the style is one of Word's.
    pub builtin: Option<BuiltinStyle>,
    pub is_default: bool,
    pub hidden: bool,
    pub semi_hidden: bool,
    pub unhide_when_used: bool,
    pub quick_format: bool,
    pub locked: bool,
    pub priority: Option<u16>,
    pub run: RunProps,
    pub paragraph: ParaProps,
    pub table: Option<TableProps>,
}

/// Style kinds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StyleKind {
    Paragraph,
    Character,
    Table,
    Numbering,
}

/// Word's built-in styles that have a fixed identity in both formats.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BuiltinStyle {
    Normal,
    /// Heading 1 through 9.
    Heading(u8),
    DefaultParagraphFont,
    TableNormal,
    NoList,
    /// Another built-in style, by its DOC style identifier (`sti`).
    Other(u16),
}

/// Lists: definitions and the instances paragraphs refer to.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Numbering {
    pub definitions: Vec<ListDefinition>,
    pub instances: Vec<ListInstance>,
}

/// A list definition (DOCX `abstractNum`, DOC `LSTF` with its levels).
#[derive(Debug, Clone, PartialEq)]
pub struct ListDefinition {
    /// A unique 32-bit identifier (DOC `lsid`, DOCX `nsid`).
    pub id: u32,
    pub template: Option<u32>,
    pub kind: ListKind,
    pub levels: Vec<ListLevel>,
    pub name: Option<String>,
}

/// How many levels a list uses.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ListKind {
    Single,
    Multi,
    HybridMulti,
}

/// One list level.
#[derive(Debug, Clone, PartialEq)]
pub struct ListLevel {
    pub start: u32,
    pub format: NumberFormat,
    /// The level text, with level placeholders as [`LevelText::Level`].
    pub text: Vec<LevelText>,
    pub alignment: LevelAlignment,
    pub suffix: LevelSuffix,
    /// Restart after a higher level; `None` uses the default (restart after
    /// any higher level), `Some(0)` never restarts.
    pub restart_after: Option<u8>,
    pub legal: bool,
    pub style: Option<usize>,
    pub paragraph: ParaProps,
    pub run: RunProps,
}

/// One piece of a level's text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum LevelText {
    Literal(String),
    /// The number of level 0 through 8.
    Level(u8),
}

/// A number format by its DOC `nfc` code; the OOXML `ST_NumberFormat`
/// vocabulary names the same codes (23 is a bullet, 255 no number).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NumberFormat(pub u8);

impl NumberFormat {
    pub const DECIMAL: Self = Self(0);
}

/// Number alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LevelAlignment {
    Left,
    Center,
    Right,
}

/// What follows the number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LevelSuffix {
    Tab,
    Space,
    Nothing,
}

/// A list instance (DOCX `num`, DOC `LFO`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListInstance {
    /// Index into [`Numbering::definitions`].
    pub definition: usize,
    /// Start overrides per level.
    pub start_overrides: Vec<(u8, u32)>,
}

/// A section.
#[derive(Debug, Clone, PartialEq)]
pub struct Section {
    /// The number of body blocks before the end of this section.
    pub end: usize,
    pub props: SectionProps,
    pub headers: HeaderFooterSet,
    pub footers: HeaderFooterSet,
}

/// Page setup and layout of a section.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SectionProps {
    pub start: SectionStart,
    pub page_width: u32,
    pub page_height: u32,
    pub landscape: bool,
    pub margin_top: i32,
    pub margin_bottom: i32,
    pub margin_left: u32,
    pub margin_right: u32,
    pub gutter: u32,
    pub header_distance: u32,
    pub footer_distance: u32,
    pub columns: Columns,
    pub title_page: bool,
    pub vertical_align: SectionVerticalAlign,
    pub right_to_left: bool,
    pub page_number_start: Option<u32>,
    pub page_number_format: Option<NumberFormat>,
    pub line_numbering: Option<LineNumbering>,
    pub text_direction: Option<CellTextDirection>,
    /// Document grid line pitch in twips.
    pub line_pitch: Option<u32>,
}

impl Default for SectionProps {
    fn default() -> Self {
        Self {
            start: SectionStart::NewPage,
            page_width: 12_240,
            page_height: 15_840,
            landscape: false,
            margin_top: 1440,
            margin_bottom: 1440,
            margin_left: 1440,
            margin_right: 1440,
            gutter: 0,
            header_distance: 720,
            footer_distance: 720,
            columns: Columns::default(),
            title_page: false,
            vertical_align: SectionVerticalAlign::Top,
            right_to_left: false,
            page_number_start: None,
            page_number_format: None,
            line_numbering: None,
            text_direction: None,
            line_pitch: None,
        }
    }
}

/// How a section starts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SectionStart {
    Continuous,
    NewColumn,
    NewPage,
    EvenPage,
    OddPage,
}

/// Section columns.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Columns {
    pub count: u16,
    /// Space between even columns in twips.
    pub space: u32,
    pub separator: bool,
    /// Explicit (width, space after) pairs for unequal columns, in twips.
    pub explicit: Vec<(u32, u32)>,
}

impl Default for Columns {
    fn default() -> Self {
        Self {
            count: 1,
            space: 720,
            separator: false,
            explicit: Vec::new(),
        }
    }
}

/// Vertical alignment of the page content.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SectionVerticalAlign {
    Top,
    Center,
    Justify,
    Bottom,
}

/// Line numbering of a section.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LineNumbering {
    pub count_by: u16,
    pub start: u16,
    pub distance: u16,
    pub restart: LineNumberRestart,
}

/// When line numbers restart.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LineNumberRestart {
    EachPage,
    EachSection,
    Continuous,
}

/// The headers or footers of a section. `None` inherits the previous
/// section's story of the same kind.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct HeaderFooterSet {
    pub default: Option<Vec<Block>>,
    pub first: Option<Vec<Block>>,
    pub even: Option<Vec<Block>>,
}

impl HeaderFooterSet {
    pub fn is_empty(&self) -> bool {
        self.default.is_none() && self.first.is_none() && self.even.is_none()
    }
}

/// A footnote or endnote.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Note {
    pub blocks: Vec<Block>,
}

/// A comment.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Comment {
    pub author: String,
    pub initials: String,
    pub date: Option<CommentDate>,
    pub blocks: Vec<Block>,
}

/// A comment timestamp to the minute.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CommentDate {
    pub year: u16,
    pub month: u8,
    pub day: u8,
    pub hour: u8,
    pub minute: u8,
}

/// Keeps each field of `$value` that differs from `$base`.
macro_rules! keep_differing {
    ($value:expr, $base:expr, $out:expr; $($field:ident),* $(,)?) => {
        $(
            if $value.$field != $base.$field {
                $out.$field = $value.$field.clone();
            }
        )*
    };
}

impl RunProps {
    /// The properties of `self` that differ from `base`: what a run states
    /// on top of the formatting it inherits.
    pub fn minus(&self, base: &Self) -> Self {
        let mut out = Self {
            style: self.style,
            revision: self.revision.clone(),
            ..Self::default()
        };
        keep_differing!(self, base, out;
            bold, bold_cs, italic, italic_cs, underline, underline_color, strike,
            double_strike, caps, small_caps, hidden, outline, shadow, emboss, imprint,
            no_proof, vertical, position, size, size_cs, color, highlight, shading,
            border, spacing, kerning, scale, right_to_left, complex_script, emphasis,
            special_vanish);
        keep_differing!(self.fonts, base.fonts, out.fonts;
            ascii, high_ansi, east_asia, complex_script, hint);
        keep_differing!(self.language, base.language, out.language; latin, east_asia, bidi);
        out
    }
}

impl ParaProps {
    /// The properties of `self` that differ from `base`.
    pub fn minus(&self, base: &Self) -> Self {
        let mut out = Self {
            style: self.style,
            ..Self::default()
        };
        keep_differing!(self, base, out;
            alignment, indent_left, indent_right, indent_first_line, indent_left_chars,
            indent_right_chars, indent_first_line_chars, space_before, space_after,
            space_before_lines, space_after_lines, space_before_auto, space_after_auto,
            line_spacing, keep_next, keep_lines, page_break_before, widow_control,
            contextual_spacing, suppress_line_numbers, suppress_auto_hyphens,
            mirror_indents, bidi, kinsoku, word_wrap, overflow_punctuation,
            top_line_punctuation, auto_space_east_asian_latin,
            auto_space_east_asian_numbers, outline_level, shading, numbering);
        if self.tabs != base.tabs {
            out.tabs.clone_from(&self.tabs);
            for inherited in &base.tabs {
                if !self
                    .tabs
                    .iter()
                    .any(|tab| tab.position == inherited.position)
                {
                    out.tabs.push(TabStop {
                        alignment: TabAlignment::Clear,
                        ..*inherited
                    });
                }
            }
        }
        keep_differing!(self.borders, base.borders, out.borders;
            top, left, bottom, right, between, bar);
        out
    }
}

/// The encoding of a picture.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ImageKind {
    /// PNG.
    Png,
    /// JPEG.
    Jpeg,
    /// GIF.
    Gif,
    /// Windows bitmap.
    Bmp,
    /// TIFF.
    Tiff,
    /// Enhanced metafile.
    Emf,
    /// Windows metafile.
    Wmf,
    /// Macintosh PICT, which a DOCX package cannot hold.
    Pict,
    /// SVG.
    Svg,
    /// Anything else.
    Other,
}
