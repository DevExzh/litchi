//! The neutral presentation model both directions convert through.
//!
//! Every measurement is in EMUs, every angle in 60000ths of a degree, every
//! font size in hundredths of a point, as DrawingML stores them. Readers
//! resolve what their format inherits (placeholder geometry, scheme colors
//! where the target cannot hold them) only as far as the writers need.

use litchi_core::RGBColor;

use super::presets::Preset;

/// A whole presentation.
#[derive(Debug, Clone, Default)]
pub(crate) struct Deck {
    /// Slide width in EMUs.
    pub(crate) width: i64,
    /// Slide height in EMUs.
    pub(crate) height: i64,
    /// Notes page width and height in EMUs.
    pub(crate) notes_size: Option<(i64, i64)>,
    /// The first slide number.
    pub(crate) first_slide_number: u32,
    /// The theme of the first master: color scheme and fonts.
    pub(crate) theme: Theme,
    /// Slide masters with their layouts.
    pub(crate) masters: Vec<Master>,
    /// Slides in presentation order.
    pub(crate) slides: Vec<Slide>,
    /// Pictures referenced by [`ImageRef`].
    pub(crate) images: Vec<Image>,
    /// Document properties.
    pub(crate) metadata: Option<litchi_core::Metadata>,
    /// Named custom shows.
    pub(crate) custom_shows: Vec<CustomShow>,
    /// Presentation-wide header and footer settings for slides.
    pub(crate) header_footer: Option<HeaderFooter>,
}

/// A picture stored once and referenced by index.
#[derive(Debug, Clone)]
pub(crate) struct Image {
    /// The encoded bytes.
    pub(crate) bytes: Vec<u8>,
    /// Their encoding.
    pub(crate) kind: crate::report::ImageKind,
}

/// An index into [`Deck::images`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ImageRef(pub(crate) usize);

/// The twelve theme colors.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ColorScheme {
    pub(crate) dark1: RGBColor,
    pub(crate) light1: RGBColor,
    pub(crate) dark2: RGBColor,
    pub(crate) light2: RGBColor,
    pub(crate) accent: [RGBColor; 6],
    pub(crate) hyperlink: RGBColor,
    pub(crate) followed_hyperlink: RGBColor,
}

impl ColorScheme {
    /// The Office 2007–2010 default scheme.
    pub(crate) const OFFICE: Self = Self {
        dark1: RGBColor::new(0, 0, 0),
        light1: RGBColor::new(0xFF, 0xFF, 0xFF),
        dark2: RGBColor::new(0x1F, 0x49, 0x7D),
        light2: RGBColor::new(0xEE, 0xEC, 0xE1),
        accent: [
            RGBColor::new(0x4F, 0x81, 0xBD),
            RGBColor::new(0xC0, 0x50, 0x4D),
            RGBColor::new(0x9B, 0xBB, 0x59),
            RGBColor::new(0x80, 0x64, 0xA2),
            RGBColor::new(0x4B, 0xAC, 0xC6),
            RGBColor::new(0xF7, 0x96, 0x46),
        ],
        hyperlink: RGBColor::new(0, 0, 0xFF),
        followed_hyperlink: RGBColor::new(0x80, 0, 0x80),
    };

    /// The color of `slot`.
    pub(crate) const fn get(&self, slot: SchemeSlot) -> RGBColor {
        match slot {
            SchemeSlot::Dark1 => self.dark1,
            SchemeSlot::Light1 => self.light1,
            SchemeSlot::Dark2 => self.dark2,
            SchemeSlot::Light2 => self.light2,
            SchemeSlot::Accent(index) => self.accent[(index as usize) % 6],
            SchemeSlot::Hyperlink => self.hyperlink,
            SchemeSlot::FollowedHyperlink => self.followed_hyperlink,
        }
    }
}

impl Default for ColorScheme {
    fn default() -> Self {
        Self::OFFICE
    }
}

/// A slot of the theme color scheme.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SchemeSlot {
    Dark1,
    Light1,
    Dark2,
    Light2,
    /// Accent 1 to 6, as 0 to 5.
    Accent(u8),
    Hyperlink,
    FollowedHyperlink,
}

/// Theme colors and fonts.
#[derive(Debug, Clone, Default)]
pub(crate) struct Theme {
    /// Theme name.
    pub(crate) name: Option<String>,
    /// The color scheme.
    pub(crate) colors: ColorScheme,
    /// Major (heading) Latin font.
    pub(crate) major_latin: Option<String>,
    /// Minor (body) Latin font.
    pub(crate) minor_latin: Option<String>,
    /// Major East Asian font.
    pub(crate) major_east_asian: Option<String>,
    /// Minor East Asian font.
    pub(crate) minor_east_asian: Option<String>,
}

/// A color as a source states it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Color {
    /// A concrete color.
    Rgb(RGBColor),
    /// A theme slot, with the color it resolves to in the source.
    Scheme(SchemeSlot, RGBColor),
}

impl Color {
    /// The concrete color.
    pub(crate) const fn rgb(self) -> RGBColor {
        match self {
            Self::Rgb(color) | Self::Scheme(_, color) => color,
        }
    }
}

/// A shape or background fill.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Fill {
    /// Not stated: inherit or the target's default.
    Inherit,
    /// No fill.
    None,
    /// One color with an opacity of 0..=100000.
    Solid { color: Color, alpha: u32 },
    /// A linear gradient: stops as (position 0..=100000, color), angle in
    /// 60000ths of a degree clockwise from left-to-right.
    Gradient { stops: Vec<(u32, Color)>, angle: i32 },
    /// A two-color pattern, by OfficeArt pattern index.
    Pattern { foreground: Color, background: Color },
    /// A stretched picture.
    Picture(ImageRef),
}

/// Line dash style.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Dash {
    Solid,
    Dot,
    Dash,
    LongDash,
    DashDot,
    LongDashDot,
    LongDashDotDot,
    SystemDash,
    SystemDot,
    SystemDashDot,
    SystemDashDotDot,
}

/// Arrowhead kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Arrow {
    None,
    Triangle,
    Stealth,
    Diamond,
    Oval,
    Open,
}

/// Arrowhead width or length.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ArrowSize {
    Small,
    Medium,
    Large,
}

/// An arrowhead.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ArrowHead {
    pub(crate) kind: Arrow,
    pub(crate) width: ArrowSize,
    pub(crate) length: ArrowSize,
}

/// A shape outline.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Line {
    /// Not stated.
    Inherit,
    /// No outline.
    None,
    /// A solid-color outline.
    Solid {
        color: Color,
        /// Width in EMUs; `None` keeps the default.
        width: Option<i64>,
        dash: Dash,
        head: Option<ArrowHead>,
        tail: Option<ArrowHead>,
    },
}

/// Position, size, rotation and flips.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct Xfrm {
    pub(crate) x: i64,
    pub(crate) y: i64,
    pub(crate) cx: i64,
    pub(crate) cy: i64,
    /// Clockwise rotation in 60000ths of a degree.
    pub(crate) rotation: i32,
    pub(crate) flip_h: bool,
    pub(crate) flip_v: bool,
}

/// One custom-geometry path command, in path coordinates.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PathCommand {
    MoveTo(i64, i64),
    LineTo(i64, i64),
    CubicTo([(i64, i64); 3]),
    Close,
}

/// One custom-geometry path.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Path {
    pub(crate) width: i64,
    pub(crate) height: i64,
    pub(crate) commands: Vec<PathCommand>,
    pub(crate) filled: bool,
    pub(crate) stroked: bool,
}

/// A shape's outline geometry.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Geometry {
    /// A preset with adjustment values in DrawingML units.
    Preset {
        preset: Preset,
        adjust: Vec<(String, i64)>,
    },
    /// Custom paths.
    Custom(Vec<Path>),
}

/// Vertical text anchoring.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Anchor {
    Top,
    Middle,
    Bottom,
}

/// Text autofit.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Autofit {
    None,
    Normal,
    Shape,
}

/// Text body layout.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct BodyProps {
    pub(crate) anchor: Option<Anchor>,
    /// Left, top, right, bottom insets in EMUs.
    pub(crate) insets: Option<[i64; 4]>,
    pub(crate) wrap: Option<bool>,
    pub(crate) autofit: Option<Autofit>,
    /// Text rotated 90 degrees clockwise (vertical).
    pub(crate) vertical: bool,
}

/// Paragraph alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Align {
    Left,
    Center,
    Right,
    Justify,
    Distributed,
}

/// Line or paragraph spacing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Spacing {
    /// Thousandths of a percent of the line: 100000 is single.
    Percent(u32),
    /// Hundredths of a point.
    Points(u32),
}

/// Automatic numbering schemes the converters map.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Numbering {
    ArabicPeriod,
    ArabicParenRight,
    RomanUpperPeriod,
    RomanLowerPeriod,
    AlphaUpperPeriod,
    AlphaLowerPeriod,
    AlphaLowerParenRight,
}

/// A paragraph bullet.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Bullet {
    /// Not stated: inherit.
    Inherit,
    /// Explicitly none.
    None,
    /// A character, with an optional font, size percent and color.
    Char {
        character: char,
        font: Option<String>,
        /// Thousandths of a percent of the text size.
        size: Option<u32>,
        color: Option<Color>,
    },
    /// Automatic numbering.
    Number { scheme: Numbering, start_at: u16 },
}

/// A hyperlink or click action.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Link {
    /// An external URL.
    Url(String),
    /// A jump to a slide of this presentation, by zero-based index.
    Slide(usize),
    NextSlide,
    PreviousSlide,
    FirstSlide,
    LastSlide,
    EndShow,
}

/// Character formatting; `None` inherits.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct RunProps {
    pub(crate) bold: Option<bool>,
    pub(crate) italic: Option<bool>,
    pub(crate) underline: Option<bool>,
    pub(crate) strike: Option<bool>,
    /// Hundredths of a point.
    pub(crate) size: Option<u32>,
    pub(crate) color: Option<Color>,
    pub(crate) latin: Option<String>,
    pub(crate) east_asian: Option<String>,
    pub(crate) complex: Option<String>,
    pub(crate) symbol: Option<String>,
    /// Superscript (positive) or subscript (negative) offset in thousandths
    /// of a percent.
    pub(crate) baseline: Option<i32>,
    pub(crate) link: Option<Link>,
}

/// A run of text, a line break, or a field placeholder text.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Run {
    pub(crate) text: String,
    pub(crate) props: RunProps,
    /// A vertical-tab line break rather than text.
    pub(crate) line_break: bool,
    /// The field this text is the current value of, if any.
    pub(crate) field: Option<FieldKind>,
}

/// Fields both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FieldKind {
    SlideNumber,
    DateTime,
    Footer,
    Header,
}

/// Paragraph formatting; `None` inherits.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ParaProps {
    pub(crate) level: u8,
    pub(crate) align: Option<Align>,
    /// Left margin in EMUs.
    pub(crate) margin_left: Option<i64>,
    /// First-line indent in EMUs, relative to the margin.
    pub(crate) indent: Option<i64>,
    pub(crate) line_spacing: Option<Spacing>,
    pub(crate) space_before: Option<Spacing>,
    pub(crate) space_after: Option<Spacing>,
    pub(crate) bullet: Bullet,
    pub(crate) right_to_left: Option<bool>,
}

impl Default for ParaProps {
    fn default() -> Self {
        Self {
            level: 0,
            align: None,
            margin_left: None,
            indent: None,
            line_spacing: None,
            space_before: None,
            space_after: None,
            bullet: Bullet::Inherit,
            right_to_left: None,
        }
    }
}

/// One paragraph.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Paragraph {
    pub(crate) props: ParaProps,
    pub(crate) runs: Vec<Run>,
    /// Properties of the paragraph mark (font size of an empty line).
    pub(crate) end_props: Option<RunProps>,
}

impl Paragraph {
    /// The paragraph's text, line breaks as `\v`.
    pub(crate) fn text(&self) -> String {
        self.runs
            .iter()
            .map(|run| if run.line_break { "\u{b}" } else { run.text.as_str() })
            .collect()
    }
}

/// A text body.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct TextBody {
    pub(crate) props: BodyProps,
    pub(crate) paragraphs: Vec<Paragraph>,
}

impl TextBody {
    /// Whether the body holds no text.
    pub(crate) fn is_empty(&self) -> bool {
        self.paragraphs
            .iter()
            .all(|paragraph| paragraph.runs.iter().all(|run| run.text.is_empty()))
    }

    /// The body's text, paragraphs joined with `\n`.
    pub(crate) fn text(&self) -> String {
        self.paragraphs
            .iter()
            .map(Paragraph::text)
            .collect::<Vec<_>>()
            .join("\n")
    }
}

/// The placeholder kinds both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum PlaceholderKind {
    Title,
    CenterTitle,
    SubTitle,
    Body,
    Object,
    Chart,
    Table,
    ClipArt,
    Diagram,
    Media,
    Picture,
    Date,
    Footer,
    SlideNumber,
    Header,
    SlideImage,
    VerticalTitle,
    VerticalBody,
    VerticalObject,
}

/// A placeholder reference.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Placeholder {
    pub(crate) kind: PlaceholderKind,
    /// The PresentationML `idx`; 0 for the first of a kind.
    pub(crate) index: u32,
}

/// A table cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Cell {
    pub(crate) text: TextBody,
    pub(crate) fill: Option<Fill>,
    /// Columns this cell spans (1 for an ordinary cell, 0 when merged into
    /// the cell to its left).
    pub(crate) grid_span: u32,
    /// Rows this cell spans (1 for an ordinary cell, 0 when merged into the
    /// cell above).
    pub(crate) row_span: u32,
    /// Left, top, right, bottom borders.
    pub(crate) borders: [Option<Line>; 4],
}

/// A table.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct Table {
    /// Column widths in EMUs.
    pub(crate) columns: Vec<i64>,
    /// Row heights in EMUs and their cells.
    pub(crate) rows: Vec<(i64, Vec<Cell>)>,
}

/// Picture cropping, as fractions of 100000 cut from each edge.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct Crop {
    pub(crate) left: i32,
    pub(crate) top: i32,
    pub(crate) right: i32,
    pub(crate) bottom: i32,
}

/// What a graphic frame or object frame holds that the converters do not
/// translate structurally.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Opaque {
    Chart,
    Diagram,
    OleObject,
    Media,
    Ink,
    Model3d,
    Other,
}

/// The variant part of a shape.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum ShapeKind {
    /// An auto shape or text box (`p:sp`).
    Shape { text_box: bool },
    /// A connector (`p:cxnSp`).
    Connector,
    /// A picture (`p:pic`).
    Picture { image: ImageRef, crop: Crop },
    /// A group (`p:grpSp`); children use the child coordinate space.
    Group {
        children: Vec<Shape>,
        /// The child offset and extent.
        child: (i64, i64, i64, i64),
    },
    /// A table (`a:tbl` in a graphic frame).
    Table(Table),
    /// A construct kept only as its fallback picture, if any.
    Opaque {
        what: Opaque,
        fallback: Option<ImageRef>,
    },
}

/// One shape of a shape tree.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Shape {
    pub(crate) id: u32,
    pub(crate) name: Option<String>,
    pub(crate) description: Option<String>,
    pub(crate) hidden: bool,
    pub(crate) kind: ShapeKind,
    pub(crate) xfrm: Option<Xfrm>,
    pub(crate) geometry: Option<Geometry>,
    pub(crate) fill: Fill,
    pub(crate) line: Line,
    pub(crate) text: Option<TextBody>,
    pub(crate) placeholder: Option<Placeholder>,
    pub(crate) click: Option<Link>,
}

impl Shape {
    /// A plain shape with nothing stated.
    pub(crate) fn new(id: u32, kind: ShapeKind) -> Self {
        Self {
            id,
            name: None,
            description: None,
            hidden: false,
            kind,
            xfrm: None,
            geometry: None,
            fill: Fill::Inherit,
            line: Line::Inherit,
            text: None,
            placeholder: None,
            click: None,
        }
    }
}

/// Default paragraph and character formatting for outline levels 1 to 9.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct ListStyle {
    pub(crate) levels: Vec<(ParaProps, RunProps)>,
}

/// The role of a slide layout, as both formats name layouts.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum LayoutRole {
    Title,
    TitleAndContent,
    SectionHeader,
    TwoContent,
    Comparison,
    TitleOnly,
    Blank,
    ContentWithCaption,
    PictureWithCaption,
    VerticalTitleAndText,
    Custom,
}

/// A slide layout.
#[derive(Debug, Clone)]
pub(crate) struct Layout {
    pub(crate) name: Option<String>,
    pub(crate) role: LayoutRole,
    pub(crate) shapes: Vec<Shape>,
    pub(crate) background: Option<Fill>,
}

/// A slide master with its layouts.
#[derive(Debug, Clone, Default)]
pub(crate) struct Master {
    pub(crate) name: Option<String>,
    pub(crate) theme: Theme,
    pub(crate) shapes: Vec<Shape>,
    pub(crate) background: Option<Fill>,
    pub(crate) title_style: ListStyle,
    pub(crate) body_style: ListStyle,
    pub(crate) other_style: ListStyle,
    pub(crate) layouts: Vec<Layout>,
}

/// Slide transition effects both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum TransitionEffect {
    None,
    Fade,
    Cut,
    Push,
    Wipe,
    Split,
    Reveal,
    RandomBar,
    Shape,
    Cover,
    Pull,
    Dissolve,
    Checker,
    Blinds,
    Strips,
    Zoom,
    Random,
    Circle,
    Diamond,
    Plus,
    Wedge,
    Wheel,
    Newsflash,
}

/// Transition direction, where the effect has one.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Direction {
    Left,
    Up,
    Right,
    Down,
    LeftUp,
    RightUp,
    LeftDown,
    RightDown,
    Horizontal,
    Vertical,
    In,
    Out,
}

/// Transition speed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Speed {
    Slow,
    Medium,
    Fast,
}

/// A slide transition.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Transition {
    pub(crate) effect: TransitionEffect,
    pub(crate) direction: Option<Direction>,
    pub(crate) speed: Speed,
    /// Advance on click.
    pub(crate) on_click: bool,
    /// Advance automatically after this many milliseconds.
    pub(crate) after_ms: Option<u32>,
}

/// A slide comment.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Comment {
    pub(crate) author: String,
    pub(crate) initials: String,
    pub(crate) text: String,
    /// Position in EMUs.
    pub(crate) x: i64,
    pub(crate) y: i64,
    /// Date as (year, month, day, hour, minute, second).
    pub(crate) date: Option<(u16, u16, u16, u16, u16, u16)>,
}

/// Which header/footer elements a slide shows.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct HeaderFooter {
    pub(crate) date: bool,
    pub(crate) slide_number: bool,
    pub(crate) footer: bool,
    pub(crate) footer_text: Option<String>,
    pub(crate) date_text: Option<String>,
}

/// One slide.
#[derive(Debug, Clone)]
pub(crate) struct Slide {
    pub(crate) hidden: bool,
    /// The master and layout this slide follows, by index.
    pub(crate) master: usize,
    pub(crate) layout: Option<usize>,
    pub(crate) shapes: Vec<Shape>,
    pub(crate) background: Option<Fill>,
    pub(crate) notes: Option<TextBody>,
    pub(crate) transition: Option<Transition>,
    pub(crate) comments: Vec<Comment>,
    pub(crate) header_footer: Option<HeaderFooter>,
    /// Animated shapes, by shape id, with what the source states.
    pub(crate) animations: Vec<Animation>,
}

/// An entrance, exit or emphasis effect on a shape.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Animation {
    pub(crate) shape_id: u32,
    pub(crate) class: AnimationClass,
}

/// The broad class of an animation effect.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum AnimationClass {
    Entrance,
    Exit,
    Emphasis,
    MotionPath,
    Other,
}

/// A named custom show listing slides by zero-based index.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CustomShow {
    pub(crate) name: String,
    pub(crate) slides: Vec<usize>,
}
