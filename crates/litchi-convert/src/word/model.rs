//! The neutral word-processing model both converters pass through.
//!
//! A reader (`from_doc`, `from_docx`) lowers its source package into a
//! [`Document`] and records what the model cannot hold; a writer (`to_doc`,
//! `to_docx`) builds the target from it and records what the target cannot
//! hold. Lengths keep the integer units both formats share: twips for
//! indents, spacing, widths and page geometry, half-points for font sizes,
//! eighths of a point for border widths and EMUs for drawing extents.

use litchi_core::{Metadata, RGBColor};

use crate::report::ImageKind;

/// A whole document.
#[derive(Debug, Clone, Default)]
pub(crate) struct Document {
    pub(crate) metadata: Metadata,
    /// Document-wide run and paragraph defaults.
    pub(crate) defaults: Defaults,
    pub(crate) styles: Vec<Style>,
    pub(crate) numbering: Numbering,
    /// The main story, in order.
    pub(crate) body: Vec<Block>,
    /// The sections, in order. Each ends after `Section::end` body blocks;
    /// the last one ends with the body.
    pub(crate) sections: Vec<Section>,
    pub(crate) footnotes: Vec<Note>,
    pub(crate) endnotes: Vec<Note>,
    pub(crate) comments: Vec<Comment>,
    pub(crate) images: Vec<ImageData>,
    pub(crate) settings: Settings,
}

/// Document-wide defaults.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Defaults {
    pub(crate) run: RunProps,
    pub(crate) paragraph: ParaProps,
}

/// Document settings both formats carry.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Settings {
    /// Distinct even and odd page headers and footers.
    pub(crate) even_and_odd_headers: bool,
    /// Default tab stop interval in twips.
    pub(crate) default_tab_stop: Option<u16>,
    /// Editing restriction.
    pub(crate) protection: Option<Protection>,
    /// Whether revisions are being tracked.
    pub(crate) track_revisions: bool,
}

/// An editing restriction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Protection {
    ReadOnly,
    Comments,
    TrackedChanges,
    Forms,
}

/// A block of a story.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Block {
    Paragraph(Paragraph),
    Table(Table),
}

/// A paragraph.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Paragraph {
    pub(crate) props: ParaProps,
    /// The formatting of the paragraph mark.
    pub(crate) mark: RunProps,
    pub(crate) inlines: Vec<Inline>,
}

impl Paragraph {
    /// The paragraph's visible text, for diagnostics and tests.
    #[cfg(test)]
    pub(crate) fn text(&self) -> String {
        let mut text = String::new();
        for inline in &self.inlines {
            match inline {
                Inline::Text { text: run, .. } => text.push_str(run),
                Inline::Tab(_) => text.push('\t'),
                _ => {},
            }
        }
        text
    }
}

/// One inline item of a paragraph.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Inline {
    /// Text without control characters.
    Text { text: String, props: RunProps },
    /// A tab character.
    Tab(RunProps),
    /// A line, page or column break.
    Break { kind: BreakKind, props: RunProps },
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
    FieldCode { code: String, props: RunProps },
    /// The separator between a field's code and its result.
    FieldSeparator(RunProps),
    /// The end of a complex field.
    FieldEnd(RunProps),
    BookmarkStart { id: u32, name: String },
    BookmarkEnd { id: u32 },
    /// A footnote or endnote reference; `index` is into
    /// [`Document::footnotes`] or [`Document::endnotes`].
    NoteReference {
        kind: NoteKind,
        index: usize,
        props: RunProps,
    },
    /// The automatic number mark inside a note's own text.
    NoteMark { kind: NoteKind, props: RunProps },
    /// A comment's range start, end and reference; `index` is into
    /// [`Document::comments`].
    CommentStart { index: usize },
    CommentEnd { index: usize },
    CommentReference { index: usize, props: RunProps },
    /// A picture.
    Picture(Picture),
    /// An Office Math zone, as OMML.
    Math { omml: String },
}

/// A break kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum BreakKind {
    Line,
    Page,
    Column,
}

/// Footnote or endnote.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NoteKind {
    Footnote,
    Endnote,
}

/// A picture placed in a story.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Picture {
    /// Index into [`Document::images`].
    pub(crate) image: usize,
    /// Displayed width and height in EMUs.
    pub(crate) width: i64,
    pub(crate) height: i64,
    /// `None` for an inline picture.
    pub(crate) floating: Option<Floating>,
    pub(crate) description: Option<String>,
    pub(crate) props: RunProps,
}

/// Placement of a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Floating {
    /// Offset from the horizontal reference in EMUs.
    pub(crate) x: i64,
    /// Offset from the vertical reference in EMUs.
    pub(crate) y: i64,
    pub(crate) horizontal_from: HorizontalFrom,
    pub(crate) vertical_from: VerticalFrom,
    pub(crate) wrap: Wrap,
    pub(crate) behind_text: bool,
}

/// Horizontal reference of a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum HorizontalFrom {
    Margin,
    Page,
    Column,
    Character,
}

/// Vertical reference of a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum VerticalFrom {
    Margin,
    Page,
    Paragraph,
    Line,
}

/// Text wrapping around a floating object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Wrap {
    None,
    Square,
    Tight,
    TopAndBottom,
    Through,
}

/// Picture bytes shared by every placement.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ImageData {
    pub(crate) bytes: Vec<u8>,
    pub(crate) kind: ImageKind,
}

/// Character formatting. `None` leaves a property to the style hierarchy.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct RunProps {
    /// Character style identifier (an index into [`Document::styles`]).
    pub(crate) style: Option<usize>,
    pub(crate) bold: Option<bool>,
    pub(crate) bold_cs: Option<bool>,
    pub(crate) italic: Option<bool>,
    pub(crate) italic_cs: Option<bool>,
    pub(crate) underline: Option<Underline>,
    pub(crate) underline_color: Option<RGBColor>,
    pub(crate) strike: Option<bool>,
    pub(crate) double_strike: Option<bool>,
    pub(crate) caps: Option<bool>,
    pub(crate) small_caps: Option<bool>,
    pub(crate) hidden: Option<bool>,
    pub(crate) outline: Option<bool>,
    pub(crate) shadow: Option<bool>,
    pub(crate) emboss: Option<bool>,
    pub(crate) imprint: Option<bool>,
    pub(crate) no_proof: Option<bool>,
    pub(crate) vertical: Option<VerticalAlign>,
    /// Baseline offset in half-points.
    pub(crate) position: Option<i16>,
    /// Size in half-points.
    pub(crate) size: Option<u16>,
    pub(crate) size_cs: Option<u16>,
    pub(crate) fonts: Fonts,
    /// `Some(None)` is automatic colour.
    pub(crate) color: Option<Option<RGBColor>>,
    pub(crate) highlight: Option<Highlight>,
    pub(crate) shading: Option<Shading>,
    pub(crate) border: Option<Border>,
    /// Character spacing in twips.
    pub(crate) spacing: Option<i16>,
    /// Minimum kerning size in half-points.
    pub(crate) kerning: Option<u16>,
    /// Horizontal scale in percent.
    pub(crate) scale: Option<u16>,
    pub(crate) language: Languages,
    pub(crate) right_to_left: Option<bool>,
    pub(crate) complex_script: Option<bool>,
    pub(crate) emphasis: Option<Emphasis>,
    pub(crate) special_vanish: Option<bool>,
    /// A tracked insertion or deletion of the run's content.
    pub(crate) revision: Option<Revision>,
}

/// A tracked change of run content.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Revision {
    pub(crate) kind: RevisionKind,
    pub(crate) author: String,
    pub(crate) date: Option<CommentDate>,
}

/// Inserted or deleted.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RevisionKind {
    Inserted,
    Deleted,
}

impl RunProps {
    /// Whether nothing is set.
    pub(crate) fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

/// Font slots of a run.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Fonts {
    pub(crate) ascii: Option<String>,
    pub(crate) high_ansi: Option<String>,
    pub(crate) east_asia: Option<String>,
    pub(crate) complex_script: Option<String>,
    pub(crate) hint: Option<FontHint>,
}

impl Fonts {
    pub(crate) fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

/// Which font slot ambiguous characters use.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FontHint {
    Default,
    EastAsia,
    ComplexScript,
}

/// Language identifiers (Windows LCIDs) of a run.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct Languages {
    pub(crate) latin: Option<u16>,
    pub(crate) east_asia: Option<u16>,
    pub(crate) bidi: Option<u16>,
}

impl Languages {
    pub(crate) fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// Underline kinds both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Underline {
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
pub(crate) enum VerticalAlign {
    Baseline,
    Superscript,
    Subscript,
}

/// The sixteen highlight colours both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Highlight {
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
pub(crate) enum Emphasis {
    None,
    Dot,
    Comma,
    Circle,
    UnderDot,
}

/// Paragraph formatting. `None` leaves a property to the style hierarchy.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct ParaProps {
    /// Paragraph style (an index into [`Document::styles`]).
    pub(crate) style: Option<usize>,
    pub(crate) alignment: Option<Alignment>,
    /// Indents in twips; a negative first-line indent is a hanging indent.
    pub(crate) indent_left: Option<i32>,
    pub(crate) indent_right: Option<i32>,
    pub(crate) indent_first_line: Option<i32>,
    /// Indents in hundredths of a character.
    pub(crate) indent_left_chars: Option<i32>,
    pub(crate) indent_right_chars: Option<i32>,
    pub(crate) indent_first_line_chars: Option<i32>,
    /// Spacing in twips.
    pub(crate) space_before: Option<u16>,
    pub(crate) space_after: Option<u16>,
    /// Spacing in hundredths of a line.
    pub(crate) space_before_lines: Option<i16>,
    pub(crate) space_after_lines: Option<i16>,
    pub(crate) space_before_auto: Option<bool>,
    pub(crate) space_after_auto: Option<bool>,
    pub(crate) line_spacing: Option<LineSpacing>,
    pub(crate) keep_next: Option<bool>,
    pub(crate) keep_lines: Option<bool>,
    pub(crate) page_break_before: Option<bool>,
    pub(crate) widow_control: Option<bool>,
    pub(crate) contextual_spacing: Option<bool>,
    pub(crate) suppress_line_numbers: Option<bool>,
    pub(crate) suppress_auto_hyphens: Option<bool>,
    pub(crate) mirror_indents: Option<bool>,
    pub(crate) bidi: Option<bool>,
    pub(crate) kinsoku: Option<bool>,
    pub(crate) word_wrap: Option<bool>,
    pub(crate) overflow_punctuation: Option<bool>,
    pub(crate) top_line_punctuation: Option<bool>,
    pub(crate) auto_space_east_asian_latin: Option<bool>,
    pub(crate) auto_space_east_asian_numbers: Option<bool>,
    /// Outline level 0 through 8.
    pub(crate) outline_level: Option<u8>,
    /// Tab stops; `None` leaves them to the style.
    pub(crate) tabs: Vec<TabStop>,
    pub(crate) borders: ParagraphBorders,
    pub(crate) shading: Option<Shading>,
    pub(crate) numbering: Option<NumberingRef>,
}

/// Paragraph alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Alignment {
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
pub(crate) enum LineSpacing {
    /// A multiple of single spacing, in 240ths of a line.
    Auto(u16),
    /// At least this many twips.
    AtLeast(u16),
    /// Exactly this many twips.
    Exact(u16),
}

/// A tab stop.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct TabStop {
    /// Position in twips.
    pub(crate) position: i32,
    pub(crate) alignment: TabAlignment,
    pub(crate) leader: TabLeader,
}

/// Tab alignment; `Clear` removes an inherited stop.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum TabAlignment {
    Left,
    Center,
    Right,
    Decimal,
    Bar,
    Clear,
}

/// Tab leader.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum TabLeader {
    None,
    Dot,
    Hyphen,
    Underscore,
    Heavy,
    MiddleDot,
}

/// Paragraph borders.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct ParagraphBorders {
    pub(crate) top: Option<Border>,
    pub(crate) left: Option<Border>,
    pub(crate) bottom: Option<Border>,
    pub(crate) right: Option<Border>,
    pub(crate) between: Option<Border>,
    pub(crate) bar: Option<Border>,
}

impl ParagraphBorders {
    pub(crate) fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// A border line.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Border {
    pub(crate) style: BorderStyle,
    /// Width in eighths of a point.
    pub(crate) width: u8,
    /// Space from the text in points.
    pub(crate) space: u8,
    /// `None` is automatic colour.
    pub(crate) color: Option<RGBColor>,
    pub(crate) shadow: bool,
}

/// Border line styles both formats share; the DOC `brcType` numbering.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum BorderStyle {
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
pub(crate) struct Shading {
    /// Pattern colour; `None` is automatic.
    pub(crate) color: Option<RGBColor>,
    /// Fill colour; `None` is automatic (no fill).
    pub(crate) fill: Option<RGBColor>,
    pub(crate) pattern: ShadingPattern,
}

/// A shading pattern by its DOC `ipat` code (0 clear, 1 solid, 2..=13 and
/// 35..=62 percentages, 14..=25 stripes and crosses). The OOXML `ST_Shd`
/// vocabulary names the same codes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ShadingPattern(pub(crate) u8);

/// A paragraph's list membership.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct NumberingRef {
    /// Index into [`Numbering::instances`]; `None` removes inherited
    /// numbering.
    pub(crate) instance: Option<usize>,
    pub(crate) level: u8,
}

/// A table.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Table {
    pub(crate) props: TableProps,
    /// Grid column widths in twips.
    pub(crate) grid: Vec<i32>,
    pub(crate) rows: Vec<Row>,
}

/// Table-level formatting.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct TableProps {
    pub(crate) style: Option<usize>,
    pub(crate) width: Option<Width>,
    pub(crate) alignment: Option<TableAlignment>,
    /// Indent from the leading margin in twips.
    pub(crate) indent: Option<i32>,
    pub(crate) borders: TableBorders,
    /// Default cell margins in twips.
    pub(crate) cell_margins: CellMargins,
    pub(crate) cell_spacing: Option<i32>,
    pub(crate) fixed_layout: bool,
    pub(crate) bidi_visual: bool,
    pub(crate) shading: Option<Shading>,
}

/// A preferred width.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Width {
    Auto,
    /// Twips.
    Twips(i32),
    /// Fiftieths of a percent.
    Percent(i32),
}

/// Table alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum TableAlignment {
    Left,
    Center,
    Right,
}

/// Table or cell borders.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct TableBorders {
    pub(crate) top: Option<Border>,
    pub(crate) left: Option<Border>,
    pub(crate) bottom: Option<Border>,
    pub(crate) right: Option<Border>,
    pub(crate) inside_horizontal: Option<Border>,
    pub(crate) inside_vertical: Option<Border>,
}

impl TableBorders {
    pub(crate) fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// Cell margins in twips.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct CellMargins {
    pub(crate) top: Option<i32>,
    pub(crate) left: Option<i32>,
    pub(crate) bottom: Option<i32>,
    pub(crate) right: Option<i32>,
}

impl CellMargins {
    pub(crate) fn is_empty(self) -> bool {
        self == Self::default()
    }
}

/// A table row.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Row {
    pub(crate) props: RowProps,
    pub(crate) cells: Vec<Cell>,
}

/// Row-level formatting.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct RowProps {
    pub(crate) height: Option<RowHeight>,
    pub(crate) header: bool,
    pub(crate) cant_split: bool,
}

/// A row height.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RowHeight {
    AtLeast(u16),
    Exact(u16),
}

/// A table cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Cell {
    pub(crate) props: CellProps,
    pub(crate) blocks: Vec<Block>,
}

/// Cell-level formatting.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct CellProps {
    /// Width in twips.
    pub(crate) width: Option<i32>,
    /// Grid columns spanned (1 when unset).
    pub(crate) grid_span: u16,
    pub(crate) vertical_merge: Option<VerticalMerge>,
    pub(crate) borders: TableBorders,
    pub(crate) shading: Option<Shading>,
    pub(crate) vertical_align: Option<CellVerticalAlign>,
    pub(crate) margins: CellMargins,
    pub(crate) no_wrap: bool,
    pub(crate) fit_text: bool,
    pub(crate) text_direction: Option<CellTextDirection>,
}

/// Vertical merge state.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum VerticalMerge {
    Restart,
    Continue,
}

/// Vertical cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellVerticalAlign {
    Top,
    Center,
    Bottom,
}

/// Cell text flow.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellTextDirection {
    LeftToRightTopToBottom,
    TopToBottomRightToLeft,
    BottomToTopLeftToRight,
    LeftToRightTopToBottomRotated,
    TopToBottomRightToLeftRotated,
    TopToBottomLeftToRightRotated,
}

/// A named style.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Style {
    /// The OOXML style identifier, unique in the document.
    pub(crate) id: String,
    /// The display name.
    pub(crate) name: String,
    pub(crate) kind: StyleKind,
    /// Parent style (index into [`Document::styles`]).
    pub(crate) based_on: Option<usize>,
    /// Style of the following paragraph.
    pub(crate) next: Option<usize>,
    pub(crate) linked: Option<usize>,
    /// The built-in identity, when the style is one of Word's.
    pub(crate) builtin: Option<BuiltinStyle>,
    pub(crate) is_default: bool,
    pub(crate) hidden: bool,
    pub(crate) semi_hidden: bool,
    pub(crate) unhide_when_used: bool,
    pub(crate) quick_format: bool,
    pub(crate) locked: bool,
    pub(crate) priority: Option<u16>,
    pub(crate) run: RunProps,
    pub(crate) paragraph: ParaProps,
    pub(crate) table: Option<TableProps>,
}

/// Style kinds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum StyleKind {
    Paragraph,
    Character,
    Table,
    Numbering,
}

/// Word's built-in styles that have a fixed identity in both formats.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum BuiltinStyle {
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
pub(crate) struct Numbering {
    pub(crate) definitions: Vec<ListDefinition>,
    pub(crate) instances: Vec<ListInstance>,
}

/// A list definition (DOCX `abstractNum`, DOC `LSTF` with its levels).
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ListDefinition {
    /// A unique 32-bit identifier (DOC `lsid`, DOCX `nsid`).
    pub(crate) id: u32,
    pub(crate) template: Option<u32>,
    pub(crate) kind: ListKind,
    pub(crate) levels: Vec<ListLevel>,
    pub(crate) name: Option<String>,
}

/// How many levels a list uses.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ListKind {
    SingleLevel,
    MultiLevel,
    HybridMultiLevel,
}

/// One list level.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ListLevel {
    pub(crate) start: u32,
    pub(crate) format: NumberFormat,
    /// The level text, with level placeholders as [`LevelText::Level`].
    pub(crate) text: Vec<LevelText>,
    pub(crate) alignment: LevelAlignment,
    pub(crate) suffix: LevelSuffix,
    /// Restart after a higher level; `None` uses the default (restart after
    /// any higher level), `Some(0)` never restarts.
    pub(crate) restart_after: Option<u8>,
    pub(crate) legal: bool,
    pub(crate) style: Option<usize>,
    pub(crate) paragraph: ParaProps,
    pub(crate) run: RunProps,
}

/// One piece of a level's text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum LevelText {
    Literal(String),
    /// The number of level 0 through 8.
    Level(u8),
}

/// A number format by its DOC `nfc` code; the OOXML `ST_NumberFormat`
/// vocabulary names the same codes (23 is a bullet, 255 no number).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct NumberFormat(pub(crate) u8);

impl NumberFormat {
    pub(crate) const DECIMAL: Self = Self(0);
    pub(crate) const BULLET: Self = Self(23);
    pub(crate) const NONE: Self = Self(255);
}

/// Number alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum LevelAlignment {
    Left,
    Center,
    Right,
}

/// What follows the number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum LevelSuffix {
    Tab,
    Space,
    Nothing,
}

/// A list instance (DOCX `num`, DOC `LFO`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ListInstance {
    /// Index into [`Numbering::definitions`].
    pub(crate) definition: usize,
    /// Start overrides per level.
    pub(crate) start_overrides: Vec<(u8, u32)>,
}

/// A section.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Section {
    /// The number of body blocks before the end of this section.
    pub(crate) end: usize,
    pub(crate) props: SectionProps,
    pub(crate) headers: HeaderFooterSet,
    pub(crate) footers: HeaderFooterSet,
}

/// Page setup and layout of a section.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct SectionProps {
    pub(crate) start: SectionStart,
    pub(crate) page_width: u32,
    pub(crate) page_height: u32,
    pub(crate) landscape: bool,
    pub(crate) margin_top: i32,
    pub(crate) margin_bottom: i32,
    pub(crate) margin_left: u32,
    pub(crate) margin_right: u32,
    pub(crate) gutter: u32,
    pub(crate) header_distance: u32,
    pub(crate) footer_distance: u32,
    pub(crate) columns: Columns,
    pub(crate) title_page: bool,
    pub(crate) vertical_align: SectionVerticalAlign,
    pub(crate) right_to_left: bool,
    pub(crate) page_number_start: Option<u32>,
    pub(crate) page_number_format: Option<NumberFormat>,
    pub(crate) line_numbering: Option<LineNumbering>,
    pub(crate) text_direction: Option<CellTextDirection>,
    /// Document grid line pitch in twips.
    pub(crate) line_pitch: Option<u32>,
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
pub(crate) enum SectionStart {
    Continuous,
    NewColumn,
    NewPage,
    EvenPage,
    OddPage,
}

/// Section columns.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Columns {
    pub(crate) count: u16,
    /// Space between even columns in twips.
    pub(crate) space: u32,
    pub(crate) separator: bool,
    /// Explicit (width, space after) pairs for unequal columns, in twips.
    pub(crate) explicit: Vec<(u32, u32)>,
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
pub(crate) enum SectionVerticalAlign {
    Top,
    Center,
    Justify,
    Bottom,
}

/// Line numbering of a section.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct LineNumbering {
    pub(crate) count_by: u16,
    pub(crate) start: u16,
    pub(crate) distance: u16,
    pub(crate) restart: LineNumberRestart,
}

/// When line numbers restart.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum LineNumberRestart {
    EachPage,
    EachSection,
    Continuous,
}

/// The headers or footers of a section. `None` inherits the previous
/// section's story of the same kind.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct HeaderFooterSet {
    pub(crate) default: Option<Vec<Block>>,
    pub(crate) first: Option<Vec<Block>>,
    pub(crate) even: Option<Vec<Block>>,
}

impl HeaderFooterSet {
    pub(crate) fn is_empty(&self) -> bool {
        self.default.is_none() && self.first.is_none() && self.even.is_none()
    }
}

/// A footnote or endnote.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Note {
    pub(crate) blocks: Vec<Block>,
}

/// A comment.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Comment {
    pub(crate) author: String,
    pub(crate) initials: String,
    pub(crate) date: Option<CommentDate>,
    pub(crate) blocks: Vec<Block>,
}

/// A comment timestamp to the minute.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct CommentDate {
    pub(crate) year: u16,
    pub(crate) month: u8,
    pub(crate) day: u8,
    pub(crate) hour: u8,
    pub(crate) minute: u8,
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
    pub(crate) fn minus(&self, base: &Self) -> Self {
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
    pub(crate) fn minus(&self, base: &Self) -> Self {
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
                if !self.tabs.iter().any(|tab| tab.position == inherited.position) {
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
