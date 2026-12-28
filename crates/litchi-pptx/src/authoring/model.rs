use litchi_core::RGBColor;

pub use litchi_drawingml::geom::{Preset, TextPreset};
pub use litchi_slide::LayoutRole;

/// A whole presentation.
#[derive(Debug, Clone, Default)]
pub struct Deck {
    /// Slide width in EMUs.
    pub width: i64,
    /// Slide height in EMUs.
    pub height: i64,
    /// Notes page width and height in EMUs.
    pub notes_size: Option<(i64, i64)>,
    /// The first slide number.
    pub first_slide_number: u32,
    /// The theme of the first master: color scheme and fonts.
    pub theme: Theme,
    /// Slide masters with their layouts.
    pub masters: Vec<Master>,
    /// The master used when printing handouts.
    pub handout_master: Option<PrintMaster>,
    /// The master used when printing speaker notes.
    pub notes_master: Option<PrintMaster>,
    /// Slides in presentation order.
    pub slides: Vec<Slide>,
    /// Pictures referenced by [`ImageRef`].
    pub images: Vec<Image>,
    /// Document properties.
    pub metadata: Option<litchi_core::Metadata>,
    /// Named custom shows.
    pub custom_shows: Vec<CustomShow>,
    /// What the reader approximated or left out.
    pub issues: Vec<Issue>,
}

/// The encoding of a picture.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PictureFormat {
    /// PNG.
    Png,
    /// JPEG.
    Jpeg,
    /// GIF.
    Gif,
    /// BMP.
    Bmp,
    /// TIFF.
    Tiff,
    /// Enhanced Metafile.
    Emf,
    /// Windows Metafile.
    Wmf,
    /// Macintosh PICT, which a PPTX package cannot hold.
    Pict,
    /// SVG.
    Svg,
    /// An encoding not recognized.
    Other,
}

impl PictureFormat {
    /// The encoding of `bytes`, recognized from its signature.
    #[must_use]
    pub fn sniff(bytes: &[u8]) -> Self {
        if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
            Self::Png
        } else if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
            Self::Jpeg
        } else if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
            Self::Gif
        } else if bytes.starts_with(b"BM") {
            Self::Bmp
        } else if bytes.starts_with(b"II*\0") || bytes.starts_with(b"MM\0*") {
            Self::Tiff
        } else if bytes.starts_with(&[1, 0, 0, 0]) && bytes.get(40..44) == Some(b" EMF") {
            Self::Emf
        } else if bytes.starts_with(&[0xD7, 0xCD, 0xC6, 0x9A])
            || matches!(bytes.get(..4), Some([1 | 2, 0, 9, 0]))
        {
            Self::Wmf
        } else if String::from_utf8_lossy(&bytes[..bytes.len().min(1024)]).contains("<svg") {
            Self::Svg
        } else {
            Self::Other
        }
    }

    /// The file extension and content type of a part holding this encoding,
    /// or `None` when a PPTX package cannot hold it.
    #[must_use]
    pub const fn part(self) -> Option<(&'static str, &'static str)> {
        match self {
            Self::Png => Some(("png", "image/png")),
            Self::Jpeg => Some(("jpeg", "image/jpeg")),
            Self::Gif => Some(("gif", "image/gif")),
            Self::Bmp => Some(("bmp", "image/bmp")),
            Self::Tiff => Some(("tiff", "image/tiff")),
            Self::Emf => Some(("emf", "image/x-emf")),
            Self::Wmf => Some(("wmf", "image/x-wmf")),
            Self::Svg => Some(("svg", "image/svg+xml")),
            Self::Pict | Self::Other => None,
        }
    }
}

/// A picture stored once and referenced by index.
#[derive(Debug, Clone)]
pub struct Image {
    /// The encoded bytes.
    pub bytes: Vec<u8>,
    /// Their encoding.
    pub kind: PictureFormat,
}

/// An index into [`Deck::images`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ImageRef(pub usize);

/// The twelve theme colors.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ColorScheme {
    pub dark1: RGBColor,
    pub light1: RGBColor,
    pub dark2: RGBColor,
    pub light2: RGBColor,
    pub accent: [RGBColor; 6],
    pub hyperlink: RGBColor,
    pub followed_hyperlink: RGBColor,
}

impl ColorScheme {
    /// The Office 2007–2010 default scheme.
    pub const OFFICE: Self = Self {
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
    pub const fn get(&self, slot: SchemeSlot) -> RGBColor {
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
pub enum SchemeSlot {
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
pub struct Theme {
    /// Theme name.
    pub name: Option<String>,
    /// The color scheme.
    pub colors: ColorScheme,
    /// Major (heading) Latin font.
    pub major_latin: Option<String>,
    /// Minor (body) Latin font.
    pub minor_latin: Option<String>,
    /// Major East Asian font.
    pub major_east_asian: Option<String>,
    /// Minor East Asian font.
    pub minor_east_asian: Option<String>,
}

/// A color as a source states it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Color {
    /// A concrete color.
    Rgb(RGBColor),
    /// A theme slot, with the color it resolves to in the source.
    Scheme(SchemeSlot, RGBColor),
}

impl Color {
    /// The concrete color.
    pub const fn rgb(self) -> RGBColor {
        match self {
            Self::Rgb(color) | Self::Scheme(_, color) => color,
        }
    }
}

/// A shape or background fill.
#[derive(Debug, Clone, PartialEq)]
pub enum Fill {
    /// Not stated: inherit or the target's default.
    Inherit,
    /// No fill.
    None,
    /// One color with an opacity of 0..=100000.
    Solid { color: Color, alpha: u32 },
    /// A linear gradient: stops as (position 0..=100000, color), angle in
    /// 60000ths of a degree clockwise from left-to-right.
    Gradient {
        stops: Vec<(u32, Color)>,
        angle: i32,
    },
    /// A two-color pattern, by OfficeArt pattern index.
    Pattern {
        foreground: Color,
        background: Color,
    },
    /// A stretched picture.
    Picture(ImageRef),
}

/// Line dash style.
#[allow(
    clippy::enum_variant_names,
    reason = "the variants are the DrawingML preset dash names"
)]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Dash {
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
pub enum Arrow {
    Triangle,
    Stealth,
    Diamond,
    Oval,
    Open,
}

/// Arrowhead width or length.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ArrowSize {
    Small,
    Medium,
    Large,
}

/// An arrowhead.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ArrowHead {
    pub kind: Arrow,
    pub width: ArrowSize,
    pub length: ArrowSize,
}

/// A shape outline.
#[derive(Debug, Clone, PartialEq)]
pub enum Line {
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
pub struct Xfrm {
    pub x: i64,
    pub y: i64,
    pub cx: i64,
    pub cy: i64,
    /// Clockwise rotation in 60000ths of a degree.
    pub rotation: i32,
    pub flip_h: bool,
    pub flip_v: bool,
}

/// One custom-geometry path command, in path coordinates.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PathCommand {
    MoveTo(i64, i64),
    LineTo(i64, i64),
    CubicTo([(i64, i64); 3]),
    Close,
}

/// One custom-geometry path.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Path {
    pub width: i64,
    pub height: i64,
    pub commands: Vec<PathCommand>,
    pub filled: bool,
    pub stroked: bool,
}

/// A shape's outline geometry.
#[derive(Debug, Clone, PartialEq)]
pub enum Geometry {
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
pub enum Anchor {
    Top,
    Middle,
    Bottom,
}

/// Text autofit.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Autofit {
    None,
    Normal,
    Shape,
}

/// A preset text outline and the values of its adjustment handles.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TextWarp {
    /// The DrawingML geometric-text preset.
    pub preset: TextPreset,
    /// The first and optional second adjustment in DrawingML units.
    pub adjustments: [Option<i64>; 2],
}

/// Text body layout.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct BodyProps {
    /// Preset text warp and its adjustment guides for geometric text.
    pub warp: Option<TextWarp>,
    pub anchor: Option<Anchor>,
    /// Left, top, right, bottom insets in EMUs.
    pub insets: Option<[i64; 4]>,
    pub wrap: Option<bool>,
    pub autofit: Option<Autofit>,
    /// Text rotated 90 degrees clockwise (vertical).
    pub vertical: bool,
}

/// Paragraph alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Align {
    Left,
    Center,
    Right,
    Justify,
    Distributed,
}

/// Line or paragraph spacing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Spacing {
    /// Thousandths of a percent of the line: 100000 is single.
    Percent(u32),
    /// Hundredths of a point.
    Points(u32),
}

/// Automatic numbering schemes the converters map.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Numbering {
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
pub enum Bullet {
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
pub enum Link {
    /// An external URL.
    Url(String),
    /// A jump to a slide of this presentation, by zero-based index.
    Slide(usize),
    NextSlide,
    PreviousSlide,
    FirstSlide,
    LastSlide,
    /// Return to the previous slide in viewing history.
    LastSlideViewed,
    /// The zero-based entry in the presentation's custom show list.
    CustomShow(usize),
    EndShow,
}

/// Character formatting; `None` inherits.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct RunProps {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strike: Option<bool>,
    /// Hundredths of a point.
    pub size: Option<u32>,
    pub color: Option<Color>,
    pub latin: Option<String>,
    pub east_asian: Option<String>,
    pub complex: Option<String>,
    pub symbol: Option<String>,
    /// Superscript (positive) or subscript (negative) offset in thousandths
    /// of a percent.
    pub baseline: Option<i32>,
    pub link: Option<Link>,
}

/// A run of text, a line break, or a field placeholder text.
#[derive(Debug, Clone, PartialEq)]
pub struct Run {
    pub text: String,
    pub props: RunProps,
    /// A vertical-tab line break rather than text.
    pub line_break: bool,
    /// The field this text is the current value of, if any.
    pub field: Option<FieldKind>,
}

/// Fields both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FieldKind {
    SlideNumber,
    DateTime,
    /// A numbered DrawingML date/time format (1 through 13).
    DateTimeFormat(u8),
}

/// Paragraph formatting; `None` inherits.
#[derive(Debug, Clone, PartialEq)]
pub struct ParaProps {
    pub level: u8,
    pub align: Option<Align>,
    /// Left margin in EMUs.
    pub margin_left: Option<i64>,
    /// First-line indent in EMUs, relative to the margin.
    pub indent: Option<i64>,
    pub line_spacing: Option<Spacing>,
    pub space_before: Option<Spacing>,
    pub space_after: Option<Spacing>,
    pub bullet: Bullet,
    pub right_to_left: Option<bool>,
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
pub struct Paragraph {
    pub props: ParaProps,
    pub runs: Vec<Run>,
    /// Properties of the paragraph mark (font size of an empty line).
    pub end_props: Option<RunProps>,
}

impl Paragraph {
    /// The paragraph's text, line breaks as `\v`.
    pub fn text(&self) -> String {
        self.runs
            .iter()
            .map(|run| {
                if run.line_break {
                    "\u{b}"
                } else {
                    run.text.as_str()
                }
            })
            .collect()
    }
}

/// A text body.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct TextBody {
    pub props: BodyProps,
    pub paragraphs: Vec<Paragraph>,
}

impl TextBody {
    /// Whether the body holds no text.
    pub fn is_empty(&self) -> bool {
        self.paragraphs
            .iter()
            .all(|paragraph| paragraph.runs.iter().all(|run| run.text.is_empty()))
    }

    /// A body of unformatted paragraphs, split at line feeds.
    #[must_use]
    pub fn plain(text: &str) -> Self {
        Self {
            props: BodyProps::default(),
            paragraphs: text
                .split('\n')
                .map(|line| Paragraph {
                    props: ParaProps::default(),
                    runs: vec![Run {
                        text: line.to_owned(),
                        props: RunProps::default(),
                        line_break: false,
                        field: None,
                    }],
                    end_props: None,
                })
                .collect(),
        }
    }

    /// The body's text, paragraphs joined with `\n`.
    pub fn text(&self) -> String {
        self.paragraphs
            .iter()
            .map(Paragraph::text)
            .collect::<Vec<_>>()
            .join("\n")
    }
}

/// The placeholder kinds both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PlaceholderKind {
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
pub struct Placeholder {
    pub kind: PlaceholderKind,
    /// The PresentationML `idx`; 0 for the first of a kind.
    pub index: u32,
}

/// A table cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Cell {
    pub text: TextBody,
    pub fill: Option<Fill>,
    /// Columns this cell spans (1 for an ordinary cell, 0 when merged into
    /// the cell to its left).
    pub grid_span: u32,
    /// Rows this cell spans (1 for an ordinary cell, 0 when merged into the
    /// cell above).
    pub row_span: u32,
    /// Left, top, right, bottom borders.
    pub borders: [Option<Line>; 4],
}

/// A table.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Table {
    /// Column widths in EMUs.
    pub columns: Vec<i64>,
    /// Row heights in EMUs and their cells.
    pub rows: Vec<(i64, Vec<Cell>)>,
}

/// Picture cropping, as fractions of 100000 cut from each edge.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Crop {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

/// What a graphic frame or object frame holds that the converters do not
/// translate structurally.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Opaque {
    Chart,
    Diagram,
    OleObject,
    Media,
    Other,
}

/// An inert embedded package payload associated with an opaque object.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OpaquePayload {
    /// OPC content type of the embedded part.
    pub content_type: String,
    /// Encoded payload bytes.
    pub bytes: Vec<u8>,
    /// The media family when this payload belongs to an audio/video picture.
    pub media_kind: Option<MediaKind>,
    /// The source target when the payload came from a linked media part.
    pub target: Option<String>,
}

/// A PresentationML audio or video payload kept inert by the authoring model.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum MediaKind {
    /// An `a:audioFile` relationship.
    Audio,
    /// An `a:videoFile` relationship.
    Video,
}

/// The variant part of a shape.
#[derive(Debug, Clone, PartialEq)]
pub enum ShapeKind {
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
    /// A classic DrawingML chart with its editable worksheet data on Sheet1.
    Chart(Box<super::chart::Spec>),
    /// A table (`a:tbl` in a graphic frame).
    Table(Table),
    /// A construct kept only as its fallback picture, if any.
    Opaque {
        what: Opaque,
        fallback: Option<ImageRef>,
        payload: Option<OpaquePayload>,
    },
}

/// One shape of a shape tree.
#[derive(Debug, Clone, PartialEq)]
pub struct Shape {
    pub id: u32,
    pub name: Option<String>,
    pub description: Option<String>,
    /// Registered application identifier of an embedded OLE frame.
    pub ole_program: Option<String>,
    /// Display the OLE object's icon instead of its document contents.
    pub ole_icon: bool,
    pub hidden: bool,
    pub kind: ShapeKind,
    pub xfrm: Option<Xfrm>,
    pub geometry: Option<Geometry>,
    pub fill: Fill,
    pub line: Line,
    pub text: Option<TextBody>,
    pub placeholder: Option<Placeholder>,
    pub click: Option<Link>,
    /// Office Math OMML carried by this shape, when present.
    pub equation: Option<String>,
}

impl Shape {
    /// A plain shape with nothing stated.
    pub fn new(id: u32, kind: ShapeKind) -> Self {
        Self {
            id,
            name: None,
            description: None,
            ole_program: None,
            ole_icon: false,
            hidden: false,
            kind,
            xfrm: None,
            geometry: None,
            fill: Fill::Inherit,
            line: Line::Inherit,
            text: None,
            placeholder: None,
            click: None,
            equation: None,
        }
    }
}

/// Default paragraph and character formatting for outline levels 1 to 9.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ListStyle {
    pub levels: Vec<(ParaProps, RunProps)>,
}

/// A slide layout.
#[derive(Debug, Clone)]
pub struct Layout {
    /// Suppress the slide master's shapes on this layout.
    pub hide_master_shapes: bool,
    pub name: Option<String>,
    pub role: LayoutRole,
    pub shapes: Vec<Shape>,
    pub background: Option<Fill>,
}

/// A slide master with its layouts.
#[derive(Debug, Clone, Default)]
pub struct Master {
    /// Header and footer defaults, when explicitly set.
    pub header_footer: Option<HeaderFooter>,
    pub theme: Theme,
    pub shapes: Vec<Shape>,
    pub background: Option<Fill>,
    pub title_style: ListStyle,
    pub body_style: ListStyle,
    pub other_style: ListStyle,
    pub layouts: Vec<Layout>,
}

/// Visibility of the four presentation header/footer placeholders.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct HeaderFooter {
    /// Display the date/time.
    pub date: bool,
    /// Display the header.
    pub header: bool,
    /// Display the footer.
    pub footer: bool,
    /// Display the page or slide number.
    pub number: bool,
}

/// Shapes, background and theme shared by notes pages or printed handouts.
#[derive(Debug, Clone, Default)]
pub struct PrintMaster {
    /// The print master's color scheme and fonts.
    pub theme: Theme,
    /// Shapes and placeholder positions on the master.
    pub shapes: Vec<Shape>,
    /// Background fill.
    pub background: Option<Fill>,
    /// Explicit header and footer visibility.
    pub header_footer: Option<HeaderFooter>,
}

/// Slide transition effects both formats share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TransitionEffect {
    None,
    Fade,
    Cut,
    Push,
    Wipe,
    Split,
    RandomBar,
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
pub enum Direction {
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
pub enum Speed {
    Slow,
    Medium,
    Fast,
}

/// A slide transition.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Transition {
    pub effect: TransitionEffect,
    pub direction: Option<Direction>,
    pub speed: Speed,
    /// Advance on click.
    pub on_click: bool,
    /// Advance automatically after this many milliseconds.
    pub after_ms: Option<u32>,
}

/// A slide comment.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Comment {
    pub author: String,
    pub initials: String,
    pub text: String,
    /// Position in EMUs.
    pub x: i64,
    pub y: i64,
    /// Date as (year, month, day, hour, minute, second).
    pub date: Option<(u16, u16, u16, u16, u16, u16)>,
}

/// One slide.
#[derive(Debug, Clone, Default)]
pub struct Slide {
    /// Suppress master and layout graphics on this slide.
    pub hide_master_shapes: bool,
    pub hidden: bool,
    /// The master and layout this slide follows, by index.
    pub master: usize,
    pub layout: Option<usize>,
    pub shapes: Vec<Shape>,
    pub background: Option<Fill>,
    pub notes: Option<TextBody>,
    pub transition: Option<Transition>,
    /// Typed PresentationML timing and build sequence for this slide.
    ///
    /// The sequence is kept separately from the shape tree so animation
    /// targets remain shape identifiers rather than being flattened into
    /// visual effects. A missing sequence means the slide has no timing.
    pub timing: Option<crate::animations::Sequence>,
    pub comments: Vec<Comment>,
}

/// A named custom show listing slides by zero-based index.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CustomShow {
    pub name: String,
    pub slides: Vec<usize>,
}

/// The content family an [`Issue`] concerns.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Subject {
    /// A hyperlink or mouse-over action.
    Hyperlinks,
    /// Hyperlink hover text.
    ScreenTips,
    /// Alpha effects outside solid fills.
    Transparency,
    /// Outline properties not carried by the authoring model.
    Outlines,
    /// Shapes and their geometry.
    Shapes,
    /// Text.
    Text,
    /// Pictures.
    Images,
    /// Slide masters and layouts.
    MastersLayouts,
    /// Audio and video.
    Media,
    /// Embedded and linked OLE objects.
    EmbeddedObjects,
    /// Charts.
    Charts,
    /// SmartArt diagrams.
    Diagrams,
    /// Ink.
    Ink,
    /// Tables.
    Tables,
    /// Comments.
    Comments,
    /// Animations.
    Animations,
    /// Slide transitions.
    Transitions,
    /// Equations.
    Equations,
    /// Embedded fonts.
    Fonts,
    /// VBA projects.
    Macros,
    /// The handout master.
    Handouts,
    /// Anything else.
    Other,
}

/// What happened to the construct an [`Issue`] concerns.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Effect {
    /// The construct could not be read and is left out.
    Unreadable,
    /// The model does not hold the construct; it is left out.
    NotRead,
    /// The construct has no model equivalent; it is left out.
    NotRepresentable,
    /// The construct is held approximately.
    Approximated,
    /// Only the construct's preview picture is held.
    PreviewOnly,
    /// The construct is held as plain shapes and text.
    Flattened,
}

/// The container of a shape an [`Issue`] concerns.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Container {
    /// A slide, by index.
    Slide(usize),
    /// A slide master, by index.
    Master(usize),
    /// A slide layout, by index.
    Layout(usize),
}

/// Where an [`Issue`] was observed.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Location {
    /// The presentation as a whole.
    Document,
    /// A slide.
    Slide {
        /// The slide index.
        slide: usize,
    },
    /// A slide master.
    Master {
        /// The master index.
        index: usize,
    },
    /// A slide layout.
    Layout {
        /// The layout index.
        index: usize,
    },
    /// A shape, by index among its siblings.
    Shape {
        /// The container.
        container: Container,
        /// The shape index.
        index: usize,
    },
}

/// A construct the reader approximated or left out.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Issue {
    /// The content family.
    pub subject: Subject,
    /// What happened.
    pub effect: Effect,
    /// Where.
    pub location: Location,
}

impl Slide {
    /// A visible slide following the first master and layout, holding
    /// `shapes`.
    #[must_use]
    pub fn new(shapes: Vec<Shape>) -> Self {
        Self {
            shapes,
            ..Self::default()
        }
    }
}
