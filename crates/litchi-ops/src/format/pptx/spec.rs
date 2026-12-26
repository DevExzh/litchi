//! The PPTX element kinds and their spec table.
//!
//! One [`Kind`] per element of the presentation vocabulary the adapter
//! knows; [`SPEC`] holds, at each kind's ordinal, its OfficeCLI type,
//! aliases, structure, identity keys, path templates, readable properties
//! and capability gap. The resolver, the query compiler, the node view and
//! `capabilities()` all read this one table.
//!
//! Property keys and their order are OfficeCLI's (`PowerPointHandler.Query.cs`
//! for the root and slides, `PowerPointHandler.NodeBuilder.cs` for shapes,
//! paragraphs and runs, `PowerPointHandler.Comments.cs` for comments).
//! Only keys the leaf answers are declared; the others are listed in
//! [`SPEC`]'s gaps.

mod keys;
mod shape;

use super::super::outline::{LINE_DASH, LINE_END};
use super::properties::Properties;
use super::write::text::glyph::Part as OutlinePart;
use super::write::text::picture_fill::Part as PicturePart;
use crate::Code;
use crate::node::spec::{ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::value::{ColorContext, LengthContext, LengthSpec, LengthStyle, Tokens, ValueType};
pub(super) use shape::SHAPE_WRITE_TABLE;

/// The element kinds of a PPTX presentation; each one's discriminant is its
/// index in [`SPEC`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(u8)]
pub(crate) enum Kind {
    /// The presentation root (`/`).
    Presentation,
    /// A slide (`/slide[N]`).
    Slide,
    /// A `p:sp` shape: a title, placeholder, text box or geometry shape.
    Shape,
    /// A `p:sp` with a `p:ph`, addressed by placeholder rules; resolves to
    /// the shape.
    Placeholder,
    /// A `p:pic`.
    Picture,
    /// A graphic frame holding a table.
    Table,
    /// A table row.
    Row,
    /// A table cell.
    Cell,
    /// A graphic frame holding a chart.
    Chart,
    /// A `p:grpSp`.
    Group,
    /// A `p:cxnSp`.
    Connector,
    /// A graphic frame holding a SmartArt diagram.
    SmartArt,
    /// A graphic frame holding an OLE object.
    Ole,
    /// A paragraph of a shape's text body.
    Paragraph,
    /// A text run (`a:r`).
    Run,
    /// A line break (`a:br`).
    LineBreak,
    /// A slide's speaker notes.
    Notes,
    /// A legacy slide comment.
    Comment,
    /// A video picture (gap).
    Video,
    /// An audio picture (gap).
    Audio,
    /// A media element (gap).
    Media,
    /// An Office Math equation.
    Equation,
    /// A slide or section zoom (gap).
    Zoom,
    /// A 3D model (gap).
    Model3d,
    /// A slide master catalog entry and shape scene.
    SlideMaster,
    /// A slide layout catalog entry and shape scene.
    SlideLayout,
    /// The theme (gap).
    Theme,
    /// A modern threaded comment.
    ModernComment,
    /// A reply to a modern comment.
    Reply,
    /// A hyperlink (gap).
    Hyperlink,
    /// A slide timing effect.
    Animation,
    /// A chart series (gap).
    Series,
    /// A chart axis (gap).
    Axis,
    /// A table grid column (gap).
    Col,
    /// A notes slide part (gap).
    NoteSlide,
    /// The notes master (gap).
    NotesMaster,
    /// A content node of a SmartArt graphic.
    SmartArtNode,
    Section,
}

impl Kind {
    /// Every kind, in ordinal order.
    pub(super) const ALL: [Self; 38] = [
        Self::Presentation,
        Self::Slide,
        Self::Shape,
        Self::Placeholder,
        Self::Picture,
        Self::Table,
        Self::Row,
        Self::Cell,
        Self::Chart,
        Self::Group,
        Self::Connector,
        Self::SmartArt,
        Self::Ole,
        Self::Paragraph,
        Self::Run,
        Self::LineBreak,
        Self::Notes,
        Self::Comment,
        Self::Video,
        Self::Audio,
        Self::Media,
        Self::Equation,
        Self::Zoom,
        Self::Model3d,
        Self::SlideMaster,
        Self::SlideLayout,
        Self::Theme,
        Self::ModernComment,
        Self::Reply,
        Self::Hyperlink,
        Self::Animation,
        Self::Series,
        Self::Axis,
        Self::Col,
        Self::NoteSlide,
        Self::NotesMaster,
        Self::SmartArtNode,
        Self::Section,
    ];

    /// The kind's spec entry.
    pub(crate) fn spec(self) -> &'static ElementSpec<Self> {
        &SPEC.elements[self as usize]
    }

    /// Whether the kind is an element of a shape tree: what a slide or a
    /// group lists, each kind with its own counter.
    pub(crate) const fn is_tree_kind(self) -> bool {
        matches!(
            self,
            Self::Shape
                | Self::Picture
                | Self::Table
                | Self::Chart
                | Self::Group
                | Self::Connector
                | Self::SmartArt
                | Self::Ole
        )
    }
}

impl ElementKind for Kind {
    const VOCABULARY: &'static Vocabulary = &vocabulary::PRESENTATION;
    const ROOT: Self = Self::Presentation;

    fn from_name(name: &str) -> Option<Self> {
        Some(match name {
            "presentation" => Self::Presentation,
            "slide" => Self::Slide,
            "shape" => Self::Shape,
            "placeholder" => Self::Placeholder,
            "picture" => Self::Picture,
            "table" => Self::Table,
            "tr" => Self::Row,
            "tc" => Self::Cell,
            "chart" => Self::Chart,
            "group" => Self::Group,
            "connector" => Self::Connector,
            "smartart" => Self::SmartArt,
            "ole" => Self::Ole,
            "paragraph" => Self::Paragraph,
            "run" => Self::Run,
            "linebreak" => Self::LineBreak,
            "notes" => Self::Notes,
            "comment" => Self::Comment,
            "video" => Self::Video,
            "audio" => Self::Audio,
            "media" => Self::Media,
            "equation" => Self::Equation,
            "zoom" => Self::Zoom,
            "model3d" => Self::Model3d,
            "slideMaster" => Self::SlideMaster,
            "slideLayout" => Self::SlideLayout,
            "theme" => Self::Theme,
            "modernComment" => Self::ModernComment,
            "reply" => Self::Reply,
            "hyperlink" => Self::Hyperlink,
            "animation" => Self::Animation,
            "series" => Self::Series,
            "axis" => Self::Axis,
            "col" => Self::Col,
            "noteSlide" => Self::NoteSlide,
            "notesMaster" => Self::NotesMaster,
            "node" => Self::SmartArtNode,
            "section" => Self::Section,
            _ => return None,
        })
    }

    fn public_identity(self, key: &str) -> bool {
        super::stacking::supported(self) && key.eq_ignore_ascii_case("id")
    }

    fn name(self) -> &'static str {
        match self {
            Self::Presentation => "presentation",
            Self::Slide => "slide",
            Self::Shape => "shape",
            Self::Placeholder => "placeholder",
            Self::Picture => "picture",
            Self::Table => "table",
            Self::Row => "tr",
            Self::Cell => "tc",
            Self::Chart => "chart",
            Self::Group => "group",
            Self::Connector => "connector",
            Self::SmartArt => "smartart",
            Self::Ole => "ole",
            Self::Paragraph => "paragraph",
            Self::Run => "run",
            Self::LineBreak => "linebreak",
            Self::Notes => "notes",
            Self::Comment => "comment",
            Self::Video => "video",
            Self::Audio => "audio",
            Self::Media => "media",
            Self::Equation => "equation",
            Self::Zoom => "zoom",
            Self::Model3d => "model3d",
            Self::SlideMaster => "slideMaster",
            Self::SlideLayout => "slideLayout",
            Self::Theme => "theme",
            Self::ModernComment => "modernComment",
            Self::Reply => "reply",
            Self::Hyperlink => "hyperlink",
            Self::Animation => "animation",
            Self::Series => "series",
            Self::Axis => "axis",
            Self::Col => "col",
            Self::NoteSlide => "noteSlide",
            Self::NotesMaster => "notesMaster",
            Self::SmartArtNode => "node",
            Self::Section => "section",
        }
    }

    fn ordinal(self) -> u8 {
        self as u8
    }
}

// Every kind's name maps back to the kind, and every vocabulary element is a
// kind: the adapter models or lists a gap for the whole presentation
// vocabulary.
const _: () = {
    let mut index = 0;
    while index < Kind::ALL.len() {
        assert!(Kind::ALL[index] as usize == index);
        index += 1;
    }
    assert!(vocabulary::PRESENTATION.elements.len() == Kind::ALL.len());
};

// ---------------------------------------------------------------------------
// Value vocabularies
// ---------------------------------------------------------------------------

/// Placeholder types, as OfficeCLI's `FormatPlaceholderType` prints them,
/// with the OOXML tokens and OfficeCLI's `ParsePlaceholderType` spellings as
/// aliases.
pub(crate) static PLACEHOLDER_TYPE: Tokens = Tokens::new(
    "placeholder type",
    &[
        "title", "ctrTitle", "body", "subtitle", "date", "footer", "slidenum", "header", "obj",
        "chart", "table", "clipart", "diagram", "media", "picture", "sldImg",
    ],
    &[
        ("centeredtitle", 1),
        ("centertitle", 1),
        ("content", 2),
        ("ctitle", 1),
        ("datetime", 4),
        ("dgm", 12),
        ("dt", 4),
        ("ftr", 5),
        ("hdr", 7),
        ("object", 8),
        ("pic", 14),
        ("sldnum", 6),
        ("slideimage", 15),
        ("slidenumber", 6),
        ("sub", 3),
        ("subtitlepres", 3),
        ("tbl", 10),
    ],
);

/// Run underline styles: OfficeCLI prints `single` and `double` for `sng`
/// and `dbl`, and every other `ST_TextUnderlineType` token as written.
pub(crate) static UNDERLINE: Tokens = Tokens::new(
    "underline",
    &[
        "single",
        "double",
        "words",
        "heavy",
        "dotted",
        "dottedHeavy",
        "dash",
        "dashHeavy",
        "dashLong",
        "dashLongHeavy",
        "dotDash",
        "dotDashHeavy",
        "dotDotDash",
        "dotDotDashHeavy",
        "wavy",
        "wavyHeavy",
        "wavyDbl",
        "none",
    ],
    // OfficeCLI also takes `true` for single and `false` for none.
    &[("dbl", 1), ("false", 17), ("sng", 0), ("true", 0)],
);

/// A table cell's vertical anchor, as OfficeCLI prints it (`top`, `center`,
/// `bottom` for `t`, `ctr`, `b`).
pub(crate) static VALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["top", "center", "bottom"],
    &[("b", 2), ("ctr", 1), ("middle", 1), ("t", 0)],
);

/// Strikethrough (`ST_TextStrikeType`), as OfficeCLI prints it.
pub(crate) static STRIKE: Tokens = Tokens::new(
    "strike",
    &["single", "double", "none"],
    &[("dblstrike", 1), ("nostrike", 2), ("sngstrike", 0)],
);

/// Capitalization (`ST_TextCapsType`).
pub(crate) static CAPS: Tokens = Tokens::new("cap", &["all", "small", "none"], &[]);

pub(crate) use super::super::presentation_values::ALIGN;

static LINE_CAP: Tokens = Tokens::new(
    "stroke cap",
    &["flat", "round", "square"],
    &[("rnd", 1), ("sq", 2)],
);
static LINE_COMPOUND: Tokens = Tokens::new(
    "compound stroke",
    &["sng", "dbl", "thickThin", "thinThick", "tri"],
    &[],
);
static LINE_ALIGN: Tokens = Tokens::new("stroke alignment", &["ctr", "in"], &[]);
static AUTO_FIT: Tokens = Tokens::new(
    "text autofit",
    &["none", "normal", "shape"],
    &[
        ("false", 0),
        ("noautofit", 0),
        ("normautofit", 1),
        ("resize", 2),
        ("shrink", 1),
        ("spautofit", 2),
        ("true", 1),
    ],
);
static TEXT_DIRECTION: Tokens = Tokens::new(
    "text orientation",
    &[
        "horizontal",
        "vertical90",
        "vertical270",
        "eaVert",
        "stacked",
        "mongolianVert",
        "wordArtVertRtl",
    ],
    &[("horz", 0), ("vert", 1), ("vert270", 2), ("wordartvert", 4)],
);

/// Reading direction.
pub(crate) static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);

/// Slide-layout type tokens accepted by PresentationML.
pub(crate) static LAYOUT_TYPE: Tokens = Tokens::new(
    "slide layout type",
    &[
        "title",
        "tx",
        "twoColTx",
        "tbl",
        "txAndChart",
        "chartAndTx",
        "dgm",
        "chart",
        "txAndClipArt",
        "clipArtAndTx",
        "titleOnly",
        "blank",
        "txAndObj",
        "objAndTx",
        "objOnly",
        "obj",
        "txAndMedia",
        "mediaAndTx",
        "objOverTx",
        "txOverObj",
        "txAndTwoObj",
        "twoObjAndTx",
        "twoObjOverTx",
        "fourObj",
        "vertTx",
        "clipArtAndVertTx",
        "vertTitleAndTx",
        "vertTitleAndTxOverChart",
        "twoObj",
        "objAndTwoObj",
        "twoObjAndObj",
        "cust",
        "secHead",
        "twoTxTwoObj",
        "objTx",
        "picTx",
    ],
    &[],
);

/// Effective status values of a modern threaded comment or reply.
pub(crate) static MODERN_STATUS: Tokens = Tokens::new(
    "modern comment status",
    &["active", "resolved", "closed"],
    &[],
);

/// Slide size presets, as OfficeCLI's root node names them.
pub(crate) static SLIDE_SIZE: Tokens = Tokens::new(
    "slide size",
    &[
        "widescreen",
        "standard",
        "16:10",
        "a4",
        "a3",
        "letter",
        "b4",
        "b5",
        "35mm",
        "overhead",
        "banner",
        "ledger",
        "custom",
    ],
    &[("16:9", 0), ("4:3", 1)],
);

pub(super) static PRINT_COLOR: Tokens = Tokens::new(
    "print color mode",
    &["clr", "gray", "bw"],
    &[("blackandwhite", 2), ("color", 0), ("grayscale", 1)],
);
pub(super) static PRINT_OUTPUT: Tokens = Tokens::new(
    "print output",
    &[
        "slides",
        "handouts1",
        "handouts2",
        "handouts3",
        "handouts4",
        "handouts6",
        "handouts9",
        "notes",
        "outline",
    ],
    &[("handout", 1), ("handouts", 1)],
);

// ---------------------------------------------------------------------------
// Length types
// ---------------------------------------------------------------------------

/// Slide sizes: printed points first (`FormatEmuPaired`).
const SLIDE_LENGTH: LengthSpec = LengthSpec::new(LengthContext::Extent, LengthStyle::PointsFirst);
/// The display spelling of a table or SmartArt coordinate is rounded.
/// The length value and transform used for editing retain all native EMUs.
const FRAME_DISPLAY: LengthSpec = LengthSpec::new(LengthContext::Emu, LengthStyle::Lossy);
/// Paragraph spacing in points (`FormatPptSpacing`).
const SPACING: LengthSpec = LengthSpec::new(LengthContext::Extent, LengthStyle::Points);
/// Paragraph indents and margins in points (`FormatPptIndentPoints`).
const INDENT: LengthSpec = LengthSpec::new(LengthContext::Emu, LengthStyle::Points);

const POSITION: ValueType = ValueType::Length(LengthSpec::POSITION);
const EXTENT: ValueType = ValueType::Length(LengthSpec::EXTENT);
const FONT_SIZE: ValueType = ValueType::Length(LengthSpec::FONT_SIZE);
const DRAWING_COLOR: ValueType = ValueType::Color(ColorContext::Drawing);

/// Declares a property table and a key enum whose discriminants are the
/// table's indices, so a node's values are looked up by index without
/// comparing key text.
macro_rules! props {
    ($(#[$meta:meta])* $table:ident, $keys:ident { $($key:ident = $name:literal : $ty:expr $(; $policy:ident)?,)+ }) => {
        $(#[$meta])*
        pub(crate) const $table: &[PropSpec] = &[$(pptx_prop!($name, $ty $(; $policy)?),)+];

        #[doc = concat!("The keys of [`", stringify!($table), "`], by index.")]
        #[derive(Debug, Clone, Copy, PartialEq, Eq)]
        pub(crate) enum $keys {
            $(
                #[doc = concat!("`", $name, "`.")]
                $key,
            )+
        }

        impl $keys {
            const ALL: &'static [Self] = &[$(Self::$key,)+];

            /// The key at `index` of the table.
            pub(crate) fn at(index: usize) -> Option<Self> {
                Self::ALL.get(index).copied()
            }
        }

        const _: () = assert!($keys::ALL.len() == $table.len());
    };
}

/// Declares a property table whose values are dispatched by the node layer
/// through the table's string key.  Catalog and related-part nodes currently
/// have no keyed value reader, so generating an unused enum and `at` helper
/// for them would fail the warning-denied build.
macro_rules! props_values {
    ($(#[$meta:meta])* $table:ident { $($key:ident = $name:literal : $ty:expr $(; $policy:ident)?,)+ }) => {
        $(#[$meta])*
        pub(crate) const $table: &[PropSpec] = &[$(pptx_prop!($name, $ty $(; $policy)?),)+];
    };
}

/// Build a property entry while keeping native metadata available to the
/// explicit raw query surface.  The workbook adapter has the same policy
/// marker; keep this local so the PPTX-only build does not depend on that
/// feature's `PropSpec` extension method.
macro_rules! pptx_prop {
    ($name:literal, $ty:expr) => {
        PropSpec::new($name, $ty)
    };
    ($name:literal, $ty:expr; write) => {
        write_only($name, $ty)
    };
    ($name:literal, $ty:expr; raw) => {
        PropSpec {
            name: $name,
            ty: $ty,
            access: crate::node::spec::Access::READ,
            raw: true,
            admission: crate::registry::Admission::NONE,
        }
    };
}

props! {
    /// The presentation root (`PowerPointHandler.Query.cs` `Get("/")`).
    ROOT_PROPS, RootKey {
        SlideWidth = "slideWidth": ValueType::Length(SLIDE_LENGTH),
        SlideHeight = "slideHeight": ValueType::Length(SLIDE_LENGTH),
        SlideSize = "slideSize": ValueType::Token(&SLIDE_SIZE),
        FirstSlideNum = "firstSlideNum": ValueType::Int,
        CompatMode = "compatMode": ValueType::Bool,
        Rtl = "rtl": ValueType::Bool,
        RemovePersonalInfo = "removePersonalInfo": ValueType::Bool,
        PrintColor = "print.colorMode": ValueType::Token(&PRINT_COLOR),
        PrintWhat = "print.what": ValueType::Token(&PRINT_OUTPUT),
        FrameSlides = "print.frameSlides": ValueType::Bool,
        HiddenSlides = "print.hiddenSlides": ValueType::Bool,
        ScaleToFitPaper = "print.scaleToFitPaper": ValueType::Bool,
        ShowLoop = "show.loop": ValueType::Bool,
        Narration = "show.narration": ValueType::Bool,
        Animation = "show.animation": ValueType::Bool,
        UseTimings = "show.useTimings": ValueType::Bool,
        DefaultFont = "defaultFont": ValueType::Text,
        Direction = "direction": ValueType::Token(&DIRECTION),
        Title = "title": ValueType::Text,
        Author = "author": ValueType::Text,
        Subject = "subject": ValueType::Text,
        Keywords = "keywords": ValueType::List,
        Description = "description": ValueType::Text,
        LastModifiedBy = "lastModifiedBy": ValueType::Text,
        RevisionNumber = "revisionNumber": ValueType::Text,
        Category = "category": ValueType::Text,
        Created = "created": ValueType::Text,
        Modified = "modified": ValueType::Text,
        ExtendedTemplate = "extended.template": ValueType::Text,
        ExtendedManager = "extended.manager": ValueType::Text,
        ExtendedCompany = "extended.company": ValueType::Text,
        ExtendedApplication = "extended.application": ValueType::Text,
        ExtendedPages = "extended.pages": ValueType::Int,
        ExtendedWords = "extended.words": ValueType::Int,
        ExtendedCharacters = "extended.characters": ValueType::Int,
        ExtendedTotalTime = "extended.totalTime": ValueType::Int,
    }
}

props! {
    /// A slide (`PowerPointHandler.Query.cs` slide branch).
    SLIDE_PROPS, SlideKey {
        Layout = "layout": ValueType::Text,
        LayoutType = "layoutType": ValueType::Text,
        Name = "name": ValueType::Text,
        Hidden = "hidden": ValueType::Bool,
        Background = "background": ValueType::Text,
        BackgroundMode = "background.mode": ValueType::Text,
        BackgroundScale = "background.scale": ValueType::Int,
        BackgroundAlpha = "background.alpha": ValueType::Int,
        Transition = "transition": ValueType::Text,
        AdvanceTime = "advanceTime": ValueType::Int,
        AdvanceClick = "advanceClick": ValueType::Bool,
    }
}

props! {
    /// A `p:sp` (`ShapeToNode`): semantic name, placeholder kind and geometry,
    /// then the first run's character properties and the first paragraph's.
    ///
    /// Drawing IDs and placeholder indices are read-only.
    SHAPE_PROPS, ShapeKey {
        Name = "name": ValueType::Text,
        PhType = "phType": ValueType::Token(&PLACEHOLDER_TYPE),
        Alt = "alt": ValueType::Text,
        Id = "id": ValueType::Int,
        IsTitle = "isTitle": ValueType::Bool,
        X = "x": POSITION,
        Y = "y": POSITION,
        Width = "width": POSITION,
        Height = "height": POSITION,
        Font = "font": ValueType::Text,
        FontLatin = "font.latin": ValueType::Text,
        FontEa = "font.ea": ValueType::Text,
        FontCs = "font.cs": ValueType::Text,
        Size = "size": FONT_SIZE,
        Bold = "bold": ValueType::Bool,
        Italic = "italic": ValueType::Bool,
        Cap = "cap": ValueType::Token(&CAPS),
        Underline = "underline": ValueType::Token(&UNDERLINE),
        Strike = "strike": ValueType::Token(&STRIKE),
        Highlight = "highlight": DRAWING_COLOR,
        Spacing = "spacing": ValueType::Number,
        Color = "color": DRAWING_COLOR,
        FlipH = "flipH": ValueType::Bool,
        FlipV = "flipV": ValueType::Bool,
        Zorder = "zorder": ValueType::Int,
        Rotation = "rotation": ValueType::Number,
        Align = "align": ValueType::Token(&ALIGN),
        LineSpacing = "lineSpacing": ValueType::Text,
        SpaceBefore = "spaceBefore": ValueType::Length(SPACING),
        SpaceAfter = "spaceAfter": ValueType::Length(SPACING),
        Indent = "indent": ValueType::Length(INDENT),
        MarginLeft = "marginLeft": ValueType::Length(INDENT),
        MarginRight = "marginRight": ValueType::Length(INDENT),
        Direction = "direction": ValueType::Token(&DIRECTION),
        Link = "link": ValueType::Text,
        Tooltip = "tooltip": ValueType::Text,
        List = "list": ValueType::Text,
        Fill = "fill": ValueType::Text,
        Line = "line": ValueType::Text,
        LineWidth = "lineWidth": EXTENT,
        Geometry = "geometry": ValueType::Text,
        Adjustments = "adj": ValueType::Text,
        Lang = "lang": ValueType::Text,
        Kern = "kern": ValueType::Int,
        BodyAnchor = "valign": ValueType::Token(&VALIGN),
        BodyDirection = "textDirection": ValueType::Token(&TEXT_DIRECTION),
        Wrap = "wrap": ValueType::Bool,
        Columns = "columns": ValueType::Int,
        Insets = "margin": ValueType::Text,
        AutoFit = "autoFit": ValueType::Token(&AUTO_FIT),
        FontScale = "fontScale": ValueType::Text,
        LineReduction = "lnSpcReduction": ValueType::Text,
        LineDash = "lineDash": ValueType::Token(&LINE_DASH),
        LineCap = "lineCap": ValueType::Token(&LINE_CAP),
        LineJoin = "lineJoin": ValueType::Text,
        MiterLimit = "miterLimit": ValueType::Int,
        Compound = "cmpd": ValueType::Token(&LINE_COMPOUND),
        LineAlign = "lineAlign": ValueType::Token(&LINE_ALIGN),
        HeadEnd = "headEnd": ValueType::Token(&LINE_END),
        TailEnd = "tailEnd": ValueType::Token(&LINE_END),
        TextFill = "textFill": ValueType::Text,
        TextOutline = "textOutline": ValueType::Text,
        TextOutlineColor = "textOutline.color": ValueType::Text,
        TextOutlineWidth = "textOutline.width": ValueType::Text,
        Superscript = "superscript": ValueType::Bool; write,
        Subscript = "subscript": ValueType::Bool; write,
        TextWarp = "textWarp": ValueType::Text,
        Opacity = "opacity": ValueType::Number,
        LineOpacity = "lineOpacity": ValueType::Number,
        Gradient = "gradient": ValueType::Text,
        LineGradient = "lineGradient": ValueType::Text,
        Pattern = "pattern": ValueType::Text,
        Shadow = "shadow": ValueType::Text,
        InnerShadow = "innerShadow": ValueType::Text,
        Glow = "glow": ValueType::Text,
        SoftEdge = "softEdge": ValueType::Text,
        Reflection = "reflection": ValueType::Text,
        Bevel = "bevel": ValueType::Text,
        BevelBottom = "bevelBottom": ValueType::Text,
        Depth = "depth": ValueType::Text,
        Lighting = "lighting": ValueType::Text,
        Material = "material": ValueType::Text,
        Image = "image": ValueType::Text,
        FillRect = "fillRect": ValueType::Text,
        SourceRect = "srcRect": ValueType::Text,
    }
}

props! {
    /// A picture, a connector, a chart, an OLE frame or a group: the
    /// properties every shape-tree element has (`PictureToNode`,
    /// `ConnectorToNode`, `ChartToNode`, `BuildGroupNode`).
    /// The individual frame types opt into exposing their drawing ID.
    FRAME_PROPS, FrameKey {
        Name = "name": ValueType::Text,
        Id = "id": ValueType::Int; raw,
        Alt = "alt": ValueType::Text,
        X = "x": POSITION,
        Y = "y": POSITION,
        Width = "width": POSITION,
        Height = "height": POSITION,
        Rotation = "rotation": ValueType::Number,
        FlipH = "flipH": ValueType::Bool,
        FlipV = "flipV": ValueType::Bool,
        Zorder = "zorder": ValueType::Int,
    }
}

props! {
    /// A chart frame (`ChartToNode`): the frame properties, then what its
    /// chart part says. The keys up to `zorder` are
    /// [`FRAME_PROPS`] in the same order.
    CHART_PROPS, ChartKey {
        Name = "name": ValueType::Text,
        Id = "id": ValueType::Int,
        Alt = "alt": ValueType::Text,
        X = "x": POSITION,
        Y = "y": POSITION,
        Width = "width": POSITION,
        Height = "height": POSITION,
        Rotation = "rotation": ValueType::Number,
        FlipH = "flipH": ValueType::Bool,
        FlipV = "flipV": ValueType::Bool,
        Zorder = "zorder": ValueType::Int,
        ChartType = "chartType": ValueType::Text,
        Title = "title": ValueType::Text,
        Legend = "legend": ValueType::Text,
        Categories = "categories": ValueType::Text,
        CatTitle = "catTitle": ValueType::Text,
    }
}

pub(super) const SERIES_PROPS: &[PropSpec] = crate::format::chart::SERIES_PROPS;

pub(crate) use crate::format::chart::axis::PROPS as AXIS_PROPS;

const _: () = assert!(ChartKey::Zorder as usize + 1 == FRAME_PROPS.len());

props! {
    /// A picture or a group (`PictureToNode`, `BuildGroupNode`): the frame
    /// properties, then its click action. The keys up to
    /// `zorder` are [`FRAME_PROPS`] in the same order.
    LINKED_FRAME_PROPS, LinkedFrameKey {
        Name = "name": ValueType::Text,
        Id = "id": ValueType::Int,
        Alt = "alt": ValueType::Text,
        X = "x": POSITION,
        Y = "y": POSITION,
        Width = "width": POSITION,
        Height = "height": POSITION,
        Rotation = "rotation": ValueType::Number,
        FlipH = "flipH": ValueType::Bool,
        FlipV = "flipV": ValueType::Bool,
        Zorder = "zorder": ValueType::Int,
        Link = "link": ValueType::Text,
        Tooltip = "tooltip": ValueType::Text,
    }
}

const _: () = assert!(LinkedFrameKey::Zorder as usize + 1 == FRAME_PROPS.len());

props! {
    /// A table (`TableToNode`), whose geometry OfficeCLI prints lossily.
    TABLE_PROPS, TableKey {
        Name = "name": ValueType::Text,
        Id = "id": ValueType::Int,
        Rows = "rows": ValueType::Int,
        Cols = "cols": ValueType::Int,
        Style = "style": ValueType::Text,
        FirstRow = "firstRow": ValueType::Bool,
        LastRow = "lastRow": ValueType::Bool,
        FirstCol = "firstCol": ValueType::Bool,
        LastCol = "lastCol": ValueType::Bool,
        BandedRows = "bandedRows": ValueType::Bool,
        BandedCols = "bandedCols": ValueType::Bool,
        X = "x": ValueType::Length(FRAME_DISPLAY),
        Y = "y": ValueType::Length(FRAME_DISPLAY),
        Width = "width": ValueType::Length(FRAME_DISPLAY),
        Height = "height": ValueType::Length(FRAME_DISPLAY),
        Zorder = "zorder": ValueType::Int,
        Alt = "alt": ValueType::Text,
        ColWidths = "colWidths": ValueType::Text,
        RowHeight = "rowHeight": POSITION,
        HorizontalBorder = "border.horizontal": ValueType::Text,
        VerticalBorder = "border.vertical": ValueType::Text,
        BorderLeft = "border.left": ValueType::Text,
        BorderRight = "border.right": ValueType::Text,
        BorderTop = "border.top": ValueType::Text,
        BorderBottom = "border.bottom": ValueType::Text,
        BorderAll = "border.all": ValueType::Text,
    }
}

props! {
    /// A SmartArt frame (`SmartArtToNode`), then what its data model says:
    /// the layout token (`list`, `process`, ... for the
    /// layouts Litchi authors, else the last segment of the layout's unique
    /// identifier), the layout's unique identifier and the node count.
    SMARTART_PROPS, SmartArtKey {
        Name = "name": ValueType::Text,
        Id = "id": ValueType::Int; raw,
        X = "x": ValueType::Length(FRAME_DISPLAY),
        Y = "y": ValueType::Length(FRAME_DISPLAY),
        Width = "width": ValueType::Length(FRAME_DISPLAY),
        Height = "height": ValueType::Length(FRAME_DISPLAY),
        Zorder = "zorder": ValueType::Int,
        Layout = "layout": ValueType::Text,
        LayoutId = "layoutId": ValueType::Text,
        NodeCount = "nodeCount": ValueType::Int,
    }
}

props! {
    /// A SmartArt content node: its one-based nesting level.
    NODE_PROPS, NodeKey {
        Level = "level": ValueType::Int,
    }
}

props! {
    /// A paragraph (`ShapeToNode` paragraph children).
    PARAGRAPH_PROPS, ParagraphKey {
        Align = "align": ValueType::Token(&ALIGN),
        Level = "level": ValueType::Int,
        Indent = "indent": ValueType::Length(INDENT),
        MarginLeft = "marginLeft": ValueType::Length(INDENT),
        MarginRight = "marginRight": ValueType::Length(INDENT),
        Direction = "direction": ValueType::Token(&DIRECTION),
        LineSpacing = "lineSpacing": ValueType::Text,
        SpaceBefore = "spaceBefore": ValueType::Length(SPACING),
        SpaceAfter = "spaceAfter": ValueType::Length(SPACING),
        Size = "size": FONT_SIZE,
        List = "list": ValueType::Text,
        Tabs = "tabs": ValueType::List,
        Lang = "lang": ValueType::Text,
    }
}

props! {
    /// A run (`RunToNode`).
    RUN_FIELDS, RunKey {
        FontLatin = "font.latin": ValueType::Text,
        FontEa = "font.ea": ValueType::Text,
        FontCs = "font.cs": ValueType::Text,
        Size = "size": FONT_SIZE,
        Bold = "bold": ValueType::Bool,
        Italic = "italic": ValueType::Bool,
        Underline = "underline": ValueType::Token(&UNDERLINE),
        Strike = "strike": ValueType::Token(&STRIKE),
        Spacing = "spacing": ValueType::Number,
        Baseline = "baseline": ValueType::Text,
        Color = "color": DRAWING_COLOR,
        Highlight = "highlight": DRAWING_COLOR,
        Cap = "cap": ValueType::Token(&CAPS),
        Kern = "kern": ValueType::Int,
        Lang = "lang": ValueType::Text,
        TextFill = "textFill": ValueType::Text,
        TextOutline = "textOutline": ValueType::Text,
        TextOutlineColor = "textOutline.color": ValueType::Text,
        TextOutlineWidth = "textOutline.width": ValueType::Text,
        Link = "link": ValueType::Text,
        Tooltip = "tooltip": ValueType::Text,
    }
}

props! {
    /// A table row (`table-row.json`): its height.
    ROW_PROPS, RowKey {
        Height = "height": POSITION,
    }
}

props! {
    /// A table cell (`TableCellToNode`): its local solid fill, vertical
    /// anchor and insets.
    CELL_PROPS, CellKey {
        Fill = "fill": DRAWING_COLOR,
        Valign = "valign": ValueType::Token(&VALIGN),
        PaddingLeft = "padding.left": EXTENT,
        PaddingRight = "padding.right": EXTENT,
        PaddingTop = "padding.top": EXTENT,
        PaddingBottom = "padding.bottom": EXTENT,
        Colspan = "colspan": ValueType::Int,
        Rowspan = "rowspan": ValueType::Int,
        Hmerge = "hmerge": ValueType::Bool,
        Vmerge = "vmerge": ValueType::Bool,
        Direction = "direction": ValueType::Token(&DIRECTION),
        Wrap = "wrap": ValueType::Bool,
        LineSpacing = "lineSpacing": ValueType::Text,
        SpaceBefore = "spaceBefore": ValueType::Length(SPACING),
        SpaceAfter = "spaceAfter": ValueType::Length(SPACING),
        BorderAll = "border.all": ValueType::Text,
        BorderLeft = "border.left": ValueType::Text,
        BorderRight = "border.right": ValueType::Text,
        BorderTop = "border.top": ValueType::Text,
        BorderBottom = "border.bottom": ValueType::Text,
        BorderDown = "border.tl2br": ValueType::Text,
        BorderUp = "border.tr2bl": ValueType::Text,
        TextDirection = "textDirection": ValueType::Token(&TEXT_DIRECTION),
        Baseline = "baseline": ValueType::Text,
        Opacity = "opacity": ValueType::Number,
        Bevel = "bevel": ValueType::Text,
        Image = "image": ValueType::Text,
    }
}

props! {
    /// Speaker notes (`PowerPointHandler.Query.cs` notes branch).
    NOTES_PROPS, NotesKey {
        Text = "text": ValueType::Text,
    }
}

props! {
    /// A legacy comment (`CommentToNode`).
    COMMENT_PROPS, CommentKey {
        Text = "text": ValueType::Text,
        Author = "author": ValueType::Text,
        Initials = "initials": ValueType::Text,
        Index = "index": ValueType::Int,
        Date = "date": ValueType::Text,
        X = "x": POSITION,
        Y = "y": POSITION,
    }
}

props_values! {
    /// A slide master catalog entry and its detached shape scene.
    MASTER_PROPS {
        Name = "name": ValueType::Text,
        Preserved = "preserved": ValueType::Bool,
        ShowDate = "showDate": ValueType::Bool,
        ShowHeader = "showHeader": ValueType::Bool,
        ShowFooter = "showFooter": ValueType::Bool,
        ShowSlideNumber = "showSlideNumber": ValueType::Bool,
        Background = "background": ValueType::Text,
        BackgroundMode = "background.mode": ValueType::Text,
        BackgroundScale = "background.scale": ValueType::Int,
        BackgroundAlpha = "background.alpha": ValueType::Int,
    }
}

props_values! {
    /// A slide layout catalog entry and its detached shape scene.
    LAYOUT_PROPS {
        Name = "name": ValueType::Text,
        Type = "type": ValueType::Token(&LAYOUT_TYPE),
        ShowDate = "showDate": ValueType::Bool,
        ShowHeader = "showHeader": ValueType::Bool,
        ShowFooter = "showFooter": ValueType::Bool,
        ShowSlideNumber = "showSlideNumber": ValueType::Bool,
        Background = "background": ValueType::Text,
        BackgroundMode = "background.mode": ValueType::Text,
        BackgroundScale = "background.scale": ValueType::Int,
        BackgroundAlpha = "background.alpha": ValueType::Int,
    }
}

props! {
    /// A modern threaded comment, with replies as child nodes. `initials`,
    /// `resolved` (the thread's `resolved` status) and `parent` (a reply's
    /// thread; never set on a thread, add only) follow OfficeCLI's
    /// `ModernCommentToNode`; the native GUID `id` is raw.
    MODERN_COMMENT_PROPS, ModernCommentKey {
        Text = "text": ValueType::Text,
        Author = "author": ValueType::Text,
        Initials = "initials": ValueType::Text,
        Created = "created": ValueType::Text,
        StartDate = "startDate": ValueType::Text,
        DueDate = "dueDate": ValueType::Text,
        Title = "title": ValueType::Text,
        Status = "status": ValueType::Token(&MODERN_STATUS),
        Resolved = "resolved": ValueType::Bool,
        Progress = "progress": ValueType::Number,
        X = "x": POSITION,
        Y = "y": POSITION,
        Parent = "parent": ValueType::Text,
        Id = "id": ValueType::Text; raw,
    }
}

props! {
    /// A reply in a modern threaded comment; `parent` is its thread's path,
    /// and the native GUID `id` is raw.
    REPLY_PROPS, ReplyKey {
        Text = "text": ValueType::Text,
        Author = "author": ValueType::Text,
        Initials = "initials": ValueType::Text,
        Created = "created": ValueType::Text,
        Status = "status": ValueType::Token(&MODERN_STATUS),
        Parent = "parent": ValueType::Text,
        Id = "id": ValueType::Text; raw,
    }
}

props! {
    /// An equation (`equation.json`): an Office Math equation of slide
    /// text, or an OLE equation object (MathType `Equation.DSMT4`, Equation
    /// Editor 3.0 `Equation.3`). `latex` is its OMML or MTEF converted to
    /// LaTeX, `omml` the Office Math XML (absent on OLE objects), `mtef` an
    /// OLE object's `Equation Native` stream (base64), `progId` its ProgID
    /// and `error` why its embedding cannot be read. The other keys are those
    /// of the text box or frame that holds it.
    EQUATION_PROPS, EquationKey {
        Latex = "latex": ValueType::Text,
        Omml = "omml": ValueType::Text,
        Mtef = "mtef": ValueType::Text,
        ProgId = "progId": ValueType::Text,
        Error = "error": ValueType::Text,
        Id = "id": ValueType::Int,
        X = "x": POSITION,
        Y = "y": POSITION,
        Width = "width": POSITION,
        Height = "height": POSITION,
    }
}

props! {
    /// A media picture (`media.json`): the frame keys of
    /// [`FRAME_PROPS`], in order, then the PowerPoint 2010 playback trim in
    /// milliseconds and the playback settings of the slide's timing.
    MEDIA_PROPS, MediaKey {
        Name = "name": ValueType::Text,
        Id = "id": ValueType::Int; raw,
        Alt = "alt": ValueType::Text,
        X = "x": POSITION,
        Y = "y": POSITION,
        Width = "width": POSITION,
        Height = "height": POSITION,
        Rotation = "rotation": ValueType::Number,
        FlipH = "flipH": ValueType::Bool,
        FlipV = "flipV": ValueType::Bool,
        Zorder = "zorder": ValueType::Int,
        TrimStart = "trimStart": ValueType::Text,
        TrimEnd = "trimEnd": ValueType::Text,
        Volume = "volume": ValueType::Number,
        AutoPlay = "autoPlay": ValueType::Bool,
        Loop = "loop": ValueType::Bool,
    }
}

props! {
    /// A shape's or run's click action (`PowerPointHandler.Query.cs`
    /// hyperlink branch).
    HYPERLINK_PROPS, HyperlinkKey {
        Link = "link": ValueType::Text,
        Tooltip = "tooltip": ValueType::Text,
    }
}

props! {
    /// A table grid column (`PowerPointHandler.Query.cs` `col` branch).
    COLUMN_PROPS, ColumnKey {
        Width = "width": POSITION,
    }
}

props! {
    /// The presentation theme (`PowerPointHandler.Theme.cs` `GetThemeNode`):
    /// the color scheme's twelve slots, the major and minor
    /// fonts, and the color scheme's name.
    THEME_FIELDS, ThemeKey {
        Dark1 = "dk1": DRAWING_COLOR,
        Light1 = "lt1": DRAWING_COLOR,
        Dark2 = "dk2": DRAWING_COLOR,
        Light2 = "lt2": DRAWING_COLOR,
        Accent1 = "accent1": DRAWING_COLOR,
        Accent2 = "accent2": DRAWING_COLOR,
        Accent3 = "accent3": DRAWING_COLOR,
        Accent4 = "accent4": DRAWING_COLOR,
        Accent5 = "accent5": DRAWING_COLOR,
        Accent6 = "accent6": DRAWING_COLOR,
        Hyperlink = "hyperlink": DRAWING_COLOR,
        FollowedHyperlink = "followedhyperlink": DRAWING_COLOR,
        HeadingFont = "headingFont": ValueType::Text,
        BodyFont = "bodyFont": ValueType::Text,
        HeadingFontEastAsian = "headingFont.ea": ValueType::Text,
        BodyFontEastAsian = "bodyFont.ea": ValueType::Text,
        HeadingFontComplexScript = "headingFont.cs": ValueType::Text,
        BodyFontComplexScript = "bodyFont.cs": ValueType::Text,
        Name = "name": ValueType::Text,
    }
}

/// OfficeCLI root spellings of the presentation theme's colors and typefaces.
pub(super) const ROOT_THEME: &[(&str, ThemeKey)] = &[
    ("theme.color.dk1", ThemeKey::Dark1),
    ("theme.color.lt1", ThemeKey::Light1),
    ("theme.color.dk2", ThemeKey::Dark2),
    ("theme.color.lt2", ThemeKey::Light2),
    ("theme.color.accent1", ThemeKey::Accent1),
    ("theme.color.accent2", ThemeKey::Accent2),
    ("theme.color.accent3", ThemeKey::Accent3),
    ("theme.color.accent4", ThemeKey::Accent4),
    ("theme.color.accent5", ThemeKey::Accent5),
    ("theme.color.accent6", ThemeKey::Accent6),
    ("theme.color.hlink", ThemeKey::Hyperlink),
    ("theme.color.folHlink", ThemeKey::FollowedHyperlink),
    ("theme.font.major.latin", ThemeKey::HeadingFont),
    ("theme.font.minor.latin", ThemeKey::BodyFont),
    ("theme.font.major.eastAsia", ThemeKey::HeadingFontEastAsian),
    ("theme.font.minor.eastAsia", ThemeKey::BodyFontEastAsian),
];

// The first root entries are settings. Metadata and theme keys have
// their own admission tables. OfficeCLI writes rtl and reads direction.
const SETTINGS_COUNT: usize = RootKey::DefaultFont as usize;
pub(super) const SETTINGS: crate::registry::Table<RootKey, SETTINGS_COUNT, 11> = {
    use crate::registry::{Access, Alias, Constraint, Entry, Table};
    use crate::value::Length;
    let mut entries = [Entry::read(ROOT_PROPS[0]); SETTINGS_COUNT];
    let mut i = 0;
    while i < SETTINGS_COUNT {
        let key = RootKey::ALL[i];
        let mut spec = ROOT_PROPS[i];
        spec.access.get = !matches!(key, RootKey::Rtl);
        entries[i] = Entry {
            spec,
            access: Access::Set(key),
            clear: false,
            constraint: match key {
                RootKey::SlideWidth | RootKey::SlideHeight => Constraint::Length {
                    min: Length::from_emu(914_400),
                    max: Length::from_emu(51_206_400),
                },
                RootKey::FirstSlideNum => Constraint::Int { min: 0, max: 9999 },
                _ => Constraint::None,
            },
        };
        i += 1;
    }
    const fn alias(name: &'static str, key: RootKey) -> Alias {
        Alias {
            name,
            entry: key as usize,
        }
    }
    Table::new(
        entries,
        [
            alias("width", RootKey::SlideWidth),
            alias("height", RootKey::SlideHeight),
            alias("compatibilitymode", RootKey::CompatMode),
            alias("firstslidenumber", RootKey::FirstSlideNum),
            alias("removepersonalinfoonsave", RootKey::RemovePersonalInfo),
            alias("printwhat", RootKey::PrintWhat),
            alias("printcolormode", RootKey::PrintColor),
            alias("showloop", RootKey::ShowLoop),
            alias("shownarration", RootKey::Narration),
            alias("showanimation", RootKey::Animation),
            alias("usetimings", RootKey::UseTimings),
        ],
    )
};
pub(crate) const SETTINGS_ALIASES: &[crate::registry::PropAlias] = &SETTINGS.prop_aliases();

pub(super) static ROOT_READ: &[PropSpec] = &{
    let mut entries = [ROOT_PROPS[0]; ROOT_PROPS.len() + ROOT_THEME.len() + keys::ROOT.len()];
    let mut i = 0;
    while i < ROOT_PROPS.len() {
        entries[i] = if i < SETTINGS_COUNT {
            SETTINGS.readable()[i]
        } else {
            ROOT_PROPS[i]
        };
        i += 1;
    }
    let mut j = 0;
    while j < ROOT_THEME.len() {
        let (name, key) = ROOT_THEME[j];
        let mut prop = THEME_CAPABILITY_PROPS[key as usize];
        prop.name = name;
        entries[i + j] = prop;
        j += 1;
    }
    let mut k = 0;
    while k < keys::ROOT.len() {
        entries[i + j + k] = keys::ROOT[k];
        k += 1;
    }
    crate::format::metadata::root_capability::<
        { ROOT_PROPS.len() + ROOT_THEME.len() + keys::ROOT.len() },
    >(&entries)
};
pub(super) static PRESENTATION_PROPS: &[PropSpec] =
    ROOT_READ.split_at(ROOT_READ.len() - keys::ROOT.len()).0;

pub(super) fn root_theme_at(index: usize) -> Option<ThemeKey> {
    ROOT_THEME
        .get(index.checked_sub(ROOT_PROPS.len())?)
        .map(|&(_, key)| key)
}

// ---------------------------------------------------------------------------
// Gaps
// ---------------------------------------------------------------------------

const fn element_gap(
    element: &'static str,
    follow_up: &'static str,
    reason: &'static str,
) -> GapSpec {
    GapSpec {
        subject: Subject::ElementWire(element),
        code: Code::UnsupportedCapability,
        follow_up,
        reason,
    }
}

const ALTERNATE: &str =
    "zoom and 3D-model frames sit in markup-compatibility content the scene reads as its fallback";
const NOTES_PARTS: &str =
    "notes slides are read through /slide[N]/notes; their parts have no adapter node";

static ZOOM_GAP: GapSpec = element_gap("zoom", "not supported yet", ALTERNATE);
static MODEL3D_GAP: GapSpec = element_gap("model3d", "not supported yet", ALTERNATE);
pub(super) use super::animation::KEYS as ANIMATION_PROPS;
pub(super) const SECTION_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("id", ValueType::Text),
    PropSpec::new("slideCount", ValueType::Int),
];
static NOTE_SLIDE_GAP: GapSpec = element_gap("noteSlide", "not supported yet", NOTES_PARTS);
static NOTES_MASTER_GAP: GapSpec = element_gap("notesMaster", "not supported yet", NOTES_PARTS);

const fn property_gap(
    element: &'static str,
    key: &'static str,
    follow_up: &'static str,
    reason: &'static str,
) -> GapSpec {
    GapSpec {
        subject: Subject::PropertyWire { element, key },
        code: Code::UnsupportedCapability,
        follow_up,
        reason,
    }
}

// ---------------------------------------------------------------------------
// The table
// ---------------------------------------------------------------------------

use Kind::{
    Animation, Audio, Axis, Cell, Chart, Col, Comment, Connector, Equation, Group, Hyperlink,
    LineBreak, Media, Model3d, ModernComment, NoteSlide, Notes, NotesMaster, Ole, Paragraph,
    Picture, Placeholder, Presentation, Reply, Row, Run, Section, Series, Shape, Slide,
    SlideLayout, SlideMaster, SmartArt, SmartArtNode, Table, Theme, Video, Zoom,
};

/// What a slide or a group may hold.
const TREE: &[Kind] = &[
    Shape,
    Placeholder,
    Picture,
    Table,
    Chart,
    Group,
    Connector,
    SmartArt,
    Ole,
    Video,
    Audio,
    Media,
];

/// Shape-tree children of a master, which also include its layout axis.
const MASTER_CHILDREN: &[Kind] = &[
    SlideLayout,
    Shape,
    Placeholder,
    Picture,
    Table,
    Chart,
    Group,
    Connector,
    SmartArt,
    Ole,
    Video,
    Audio,
    Media,
];

/// Shape-tree children of a layout.
const LAYOUT_CHILDREN: &[Kind] = &[
    Shape,
    Placeholder,
    Picture,
    Table,
    Chart,
    Group,
    Connector,
    SmartArt,
    Ole,
    Video,
    Audio,
    Media,
];

/// The containers of a shape-tree element.
const TREE_PARENTS: &[Kind] = &[Slide, Group, SlideMaster, SlideLayout];

/// The identities of a shape-tree element. `name` is the ordinary semantic
/// selector; `id` remains registered so an explicitly raw path can resolve
/// producer metadata, but it is filtered from ordinary capability output.
const SHAPE_IDS: &[&str] = &["id", "name"];

/// One element with no gap.
const fn element(
    kind: Kind,
    name: &'static str,
    aliases: &'static [&'static str],
    parents: &'static [Kind],
    children: &'static [Kind],
    identities: &'static [&'static str],
    paths: &'static [&'static str],
    props: &'static [PropSpec],
) -> ElementSpec<Kind> {
    ElementSpec {
        kind,
        element: crate::vocab::kind_of(name),
        aliases,
        parents,
        children,
        identities,
        paths,
        props,
        gap: None,
    }
}

/// One element the adapter lists as a gap.
const fn gap(
    kind: Kind,
    name: &'static str,
    aliases: &'static [&'static str],
    parents: &'static [Kind],
    children: &'static [Kind],
    paths: &'static [&'static str],
    gap: &'static GapSpec,
) -> ElementSpec<Kind> {
    ElementSpec {
        kind,
        element: crate::vocab::kind_of(name),
        aliases,
        parents,
        children,
        identities: &[],
        paths,
        props: &[],
        gap: Some(gap),
    }
}

/// The PPTX spec table.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: Presentation,
    elements: &[
        element(
            Presentation,
            "presentation",
            &["presentation"],
            &[],
            &[Slide, SlideMaster, Theme, NotesMaster, Section],
            &[],
            &["/"],
            ROOT_READ,
        ),
        element(
            Slide,
            "slide",
            &["slide"],
            &[Presentation],
            &[
                Shape,
                Placeholder,
                Picture,
                Table,
                Chart,
                Group,
                Connector,
                SmartArt,
                Ole,
                Video,
                Audio,
                Media,
                Notes,
                Comment,
                Equation,
                Animation,
                Zoom,
                Model3d,
                ModernComment,
                NoteSlide,
            ],
            &[],
            &["/slide[N]"],
            SLIDE_READ_PROPS,
        ),
        element(
            Shape,
            "shape",
            &["shape", "textbox", "title"],
            &[Slide, Group, SlideMaster, SlideLayout],
            &[Paragraph, Equation, Hyperlink, Animation],
            SHAPE_IDS,
            &[
                "/slide[N]/shape[@id=ID]",
                "/slide[N]/shape[N]",
                "/slide[N]/shape[@name=NAME]",
                "/slide[N]/group[@id=ID]/shape[@id=ID]",
            ],
            SHAPE_FIELDS.split_at(SHAPE_FIELDS.len() - 1).0,
        ),
        element(
            Placeholder,
            "placeholder",
            &["ph", "placeholder"],
            TREE_PARENTS,
            &[Paragraph],
            &["type", "idx", "id", "name"],
            &[
                "/slide[N]/placeholder[N]",
                "/slide[N]/placeholder[TYPE]",
                "/slide[N]/placeholder[@type=TYPE][@idx=K]",
            ],
            SHAPE_FIELDS.split_at(SHAPE_FIELDS.len() - 1).0,
        ),
        element(
            Picture,
            "picture",
            &["image", "img", "pic", "picture"],
            TREE_PARENTS,
            &[Animation],
            SHAPE_IDS,
            &["/slide[N]/picture[@id=ID]", "/slide[N]/picture[N]"],
            PICTURE_PROPS,
        ),
        element(
            Table,
            "table",
            &["table"],
            TREE_PARENTS,
            &[Row, Col],
            SHAPE_IDS,
            &["/slide[N]/table[@id=ID]", "/slide[N]/table[N]"],
            TABLE_READ_PROPS,
        ),
        element(
            Row,
            "tr",
            &["row", "tr"],
            &[Table],
            &[Cell],
            &[],
            &["/slide[N]/table[N]/tr[N]"],
            ROW_PROPS,
        ),
        element(
            Cell,
            "tc",
            &["cell", "tc"],
            &[Row],
            &[Paragraph],
            &[],
            &["/slide[N]/table[N]/tr[N]/tc[N]"],
            CELL_READ_PROPS,
        ),
        element(
            Chart,
            "chart",
            &["chart"],
            TREE_PARENTS,
            &[Series, Axis, Animation],
            SHAPE_IDS,
            &["/slide[N]/chart[@id=ID]", "/slide[N]/chart[N]"],
            CHART_PROPS,
        ),
        element(
            Group,
            "group",
            &["group"],
            TREE_PARENTS,
            TREE,
            SHAPE_IDS,
            &["/slide[N]/group[@id=ID]", "/slide[N]/group[N]"],
            GROUP_CAPABILITY_PROPS,
        ),
        element(
            Connector,
            "connector",
            &["connection", "connector"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/connector[@id=ID]", "/slide[N]/connector[N]"],
            CONNECTOR_PROPS,
        ),
        element(
            SmartArt,
            "smartart",
            &["smartart"],
            TREE_PARENTS,
            &[SmartArtNode],
            SHAPE_IDS,
            &["/slide[N]/smartart[@id=ID]", "/slide[N]/smartart[N]"],
            SMARTART_PROPS,
        ),
        element(
            Ole,
            "ole",
            &["embed", "object", "ole", "oleobject"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/ole[@id=ID]", "/slide[N]/ole[N]"],
            FRAME_PROPS,
        ),
        element(
            Paragraph,
            "paragraph",
            &["p", "paragraph"],
            &[Shape, Placeholder, Cell, Notes],
            &[Run, LineBreak],
            &[],
            &[
                "/slide[N]/shape[@id=ID]/paragraph[N]",
                "/slide[N]/table[N]/tr[N]/tc[N]/paragraph[N]",
                "/slide[N]/notes/paragraph[N]",
            ],
            PARAGRAPH_READ_PROPS,
        ),
        element(
            Run,
            "run",
            &["r", "run"],
            &[Paragraph],
            &[Hyperlink],
            &[],
            &[
                "/slide[N]/shape[@id=ID]/paragraph[N]/run[N]",
                "/slide[N]/shape[@id=ID]/run[N]",
            ],
            RUN_CAPABILITY_PROPS
                .split_at(RUN_CAPABILITY_PROPS.len() - RUN_WRITE_ONLY)
                .0,
        ),
        element(
            LineBreak,
            "linebreak",
            &["br", "linebreak"],
            &[Paragraph],
            &[],
            &[],
            &["/slide[N]/shape[@id=ID]/paragraph[N]/linebreak[N]"],
            &[],
        ),
        element(
            Notes,
            "notes",
            &["notes"],
            &[Slide],
            &[Paragraph],
            &[],
            &["/slide[N]/notes"],
            NOTES_PROPS,
        ),
        element(
            Comment,
            "comment",
            &["comment"],
            &[Slide],
            &[],
            &[],
            &["/slide[N]/comment[N]"],
            COMMENT_PROPS,
        ),
        element(
            Video,
            "video",
            &["video"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/video[N]"],
            MEDIA_PROPS,
        ),
        element(
            Audio,
            "audio",
            &["audio"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/audio[N]"],
            MEDIA_PROPS,
        ),
        element(
            Media,
            "media",
            &["media"],
            TREE_PARENTS,
            &[],
            &[],
            &["/slide[N]/media[N]"],
            MEDIA_PROPS,
        ),
        element(
            Equation,
            "equation",
            &["equation", "math"],
            &[Slide, Shape],
            &[],
            &[],
            &["/slide[N]/shape[N]/equation[N]", "/slide[N]/equation[N]"],
            EQUATION_PROPS,
        ),
        gap(
            Zoom,
            "zoom",
            &["slidezoom", "zoom"],
            &[Slide],
            &[],
            &["/slide[N]/zoom[N]"],
            &ZOOM_GAP,
        ),
        gap(
            Model3d,
            "model3d",
            &["3dmodel", "model3d"],
            &[Slide],
            &[],
            &["/slide[N]/model3d[N]"],
            &MODEL3D_GAP,
        ),
        element(
            SlideMaster,
            "slideMaster",
            &["slidemaster"],
            &[Presentation],
            MASTER_CHILDREN,
            &[],
            &["/slidemaster[N]"],
            MASTER_CAPABILITY_PROPS,
        ),
        element(
            SlideLayout,
            "slideLayout",
            &["layout", "slidelayout"],
            &[SlideMaster],
            LAYOUT_CHILDREN,
            &[],
            &["/slidemaster[N]/slidelayout[N]", "/slidelayout[N]"],
            LAYOUT_CAPABILITY_PROPS,
        ),
        element(
            Theme,
            "theme",
            &["theme"],
            &[Presentation],
            &[],
            &[],
            &["/theme"],
            THEME_PROPS,
        ),
        element(
            ModernComment,
            "modernComment",
            &[
                "modern-comment",
                "moderncomment",
                "thread",
                "threadedcomment",
            ],
            &[Slide],
            &[Reply],
            &[],
            &["/slide[N]/moderncomment[N]"],
            MODERN_COMMENT_PROPS,
        ),
        element(
            Reply,
            "reply",
            &["reply"],
            &[ModernComment],
            &[],
            &[],
            &["/slide[N]/moderncomment[N]/reply[N]"],
            REPLY_PROPS,
        ),
        element(
            Hyperlink,
            "hyperlink",
            &["hlink", "hyperlink"],
            &[Shape, Run],
            &[],
            &[],
            &[
                "/slide[N]/shape[N]/hyperlink",
                "/slide[N]/shape[N]/paragraph[N]/run[N]/hyperlink",
            ],
            HYPERLINK_PROPS,
        ),
        element(
            Animation,
            "animation",
            &["animate", "animation"],
            &[Slide, Shape, Picture, Chart],
            &[],
            &[],
            &[
                "/slide[N]/animation[N]",
                "/slide[N]/shape[N]/animation[N]",
                "/slide[N]/chart[N]/animation[N]",
                "/slide[N]/picture[N]/animation[N]",
            ],
            ANIMATION_PROPS,
        ),
        element(
            Series,
            "series",
            &["series"],
            &[Chart],
            &[],
            &["id"],
            &[
                "/slide[N]/chart[N]/series[N]",
                "/slide[N]/chart[N]/series[@id=ID]",
            ],
            SERIES_PROPS,
        ),
        element(
            Axis,
            "axis",
            &["axis"],
            &[Chart],
            &[],
            &["role"],
            &[
                "/slide[N]/chart[N]/axis[@role=ROLE]",
                "/slide[N]/chart[N]/axis[N]",
            ],
            AXIS_PROPS,
        ),
        element(
            Col,
            "col",
            &["col", "column"],
            &[Table],
            &[],
            &[],
            &["/slide[N]/table[N]/col[N]"],
            COLUMN_PROPS,
        ),
        gap(
            NoteSlide,
            "noteSlide",
            &["noteslide"],
            &[Slide],
            &[],
            &["/slide[N]/noteSlide"],
            &NOTE_SLIDE_GAP,
        ),
        gap(
            NotesMaster,
            "notesMaster",
            &["notesmaster"],
            &[Presentation],
            &[],
            &["/notesMaster"],
            &NOTES_MASTER_GAP,
        ),
        element(
            SmartArtNode,
            "node",
            &["node"],
            &[SmartArt, SmartArtNode],
            &[SmartArtNode],
            &[],
            &[
                "/slide[N]/smartart[N]/node[N]",
                "/slide[N]/smartart[N]/node[N]/node[N]",
            ],
            NODE_PROPS,
        ),
        element(
            Section,
            "section",
            &["section"],
            &[Presentation],
            &[],
            &[],
            &["/section[N]"],
            SECTION_PROPS,
        ),
    ],
    gaps: &[
        // OfficeCLI's Mermaid `diagram`.
        GapSpec {
            subject: Subject::ElementWire("diagram"),
            code: Code::UnsupportedPath,
            follow_up: "none: out of scope",
            reason: "OfficeCLI's diagram renders Mermaid text into shapes or a picture; rendering is outside the unified API, and SmartArt is the smartart element",
        },
        property_gap(
            "slide",
            "notes",
            "not supported yet",
            "the slide's notes live in another part; read /slide[N]/notes",
        ),
        property_gap(
            "picture",
            "mediaType",
            "not supported yet",
            "a picture node does not report its media kind; read /slide[N]/video[N] or audio[N]",
        ),
    ],
};

check_format_spec!(SPEC);

#[derive(Clone, Copy)]
pub(super) enum ShapeSetter {
    Name,
    Text,
    X,
    Y,
    Width,
    Height,
    /// Rich formatting applied to every paragraph and run of the text body.
    Format(TextSetter),
    /// The click action (`link`, `tooltip`), written through the
    /// hyperlink verbs rather than the text edit.
    Click(ClickKey),
}

/// The click-action keys of shapes, runs, pictures and groups.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ClickKey {
    Link,
    Tooltip,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum DrawingKey {
    Rotation,
    FlipH,
    FlipV,
    Line,
    LineWidth,
    LineDash,
    LineCap,
    LineJoin,
    MiterLimit,
    Compound,
    LineAlign,
    HeadEnd,
    TailEnd,
    Crop,
    CropSide(usize),
    Opacity,
    Brightness,
    Contrast,
    Compression,
}

/// Rich text assignments for shapes, paragraphs, runs and table cells
/// (`litchi_pptx::opened::TextProperties`).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum TextSetter {
    Style(ShapeKey),
    Text,
    Bold,
    Italic,
    Size,
    Color,
    Font,
    FontLatin,
    FontEa,
    FontCs,
    Lang,
    Spacing,
    Baseline,
    Kern,
    Highlight,
    Cap,
    BodyAnchor,
    BodyDirection,
    Wrap,
    Columns,
    Insets,
    AutoFit,
    FontScale,
    LineReduction,
    /// The preset shape the text follows (`a:prstTxWarp`).
    TextWarp,
    /// A color, a gradient or no fill for the glyphs.
    TextFill,
    /// The outline of the glyphs (`a:rPr/a:ln`).
    TextOutline(OutlinePart),
    /// The opacity of a cell's fill, a fraction or a percentage.
    CellOpacity,
    /// The bevel of a cell (`a:cell3D/a:bevel`).
    CellBevel,
    /// The picture that fills a shape or cell, or its placement.
    Picture(PicturePart),
    /// Raised or lowered text, by this baseline offset.
    Script(i32),
    Level,
    Tabs,
    ParagraphLang,
    ParagraphSpacing,
    Indent,
    MarginLeft,
    MarginRight,
    Direction,
    LineSpacing,
    SpaceBefore,
    SpaceAfter,
    List,
    Align,
    Fill,
    Drawing(DrawingKey),
    /// A shape's own fill (`p:spPr`), `none` or a colour.
    ShapeFill,
    Adjustments,
    /// A shape's preset geometry (`a:prstGeom`).
    Geometry,
    /// A run's click action, written through the hyperlink
    /// verbs rather than the text edit.
    Click(ClickKey),
    /// `a:rPr@u`.
    Underline,
    /// `a:rPr@strike`.
    Strike,
    /// A table cell's vertical anchor.
    Valign,
    /// One table cell inset.
    Margin(litchi_pptx::opened::CellMargin),
    Border(Option<litchi_pptx::table::CellEdge>),
    Span(u8),
    /// Every table cell inset at once (`padding`).
    Padding,
}

/// A text write entry that a new paragraph or run also takes.
const fn text_add_entry(spec: PropSpec, setter: TextSetter) -> crate::registry::Entry<TextSetter> {
    let mut entry = text_entry(spec, setter);
    entry.access = crate::registry::Access::SetAndAdd(setter);
    entry
}

/// A write entry for `spec` with a text setter; `get` keeps the spec's
/// read flag (write-only entries have none).
pub(super) const fn bounds_constraint(name: &str, min_extent: i64) -> crate::registry::Constraint {
    use crate::registry::Constraint;
    use crate::value::Length;
    use litchi_drawingml::coordinate::{MAX_EMU, MIN_EMU};
    let min = if const_eq(name, "x") || const_eq(name, "y") {
        MIN_EMU
    } else if const_eq(name, "width") || const_eq(name, "height") {
        min_extent
    } else {
        return Constraint::None;
    };
    Constraint::Length {
        min: Length::from_emu(min),
        max: Length::from_emu(MAX_EMU),
    }
}

pub(super) const fn drawing_constraint(key: DrawingKey) -> crate::registry::Constraint {
    use crate::registry::Constraint;
    match key {
        DrawingKey::Brightness | DrawingKey::Contrast => Constraint::Number {
            min: -100.0,
            max: 100.0,
        },
        // Opacity is a fraction, as the picture reader reports it and as
        // shape creation accepts it.
        DrawingKey::Opacity => Constraint::Number { min: 0.0, max: 1.0 },
        DrawingKey::CropSide(_) => Constraint::Number {
            min: i32::MIN as f64 / 1000.0,
            max: i32::MAX as f64 / 1000.0,
        },
        DrawingKey::MiterLimit => Constraint::Int {
            min: 0,
            max: i32::MAX as i64,
        },
        DrawingKey::LineWidth => Constraint::Length {
            min: crate::value::Length::from_emu(0),
            max: crate::value::Length::from_emu(20_116_800),
        },
        DrawingKey::Rotation => Constraint::Number {
            min: i32::MIN as f64 / 60_000.0,
            max: i32::MAX as f64 / 60_000.0,
        },
        _ => Constraint::None,
    }
}

const fn text_constraint(setter: TextSetter) -> crate::registry::Constraint {
    use crate::registry::Constraint;
    use crate::value::Length;
    match setter {
        TextSetter::Font
        | TextSetter::FontLatin
        | TextSetter::FontEa
        | TextSetter::FontCs
        | TextSetter::Lang
        | TextSetter::ParagraphLang => Constraint::NotEmpty,
        TextSetter::Level => Constraint::Int { min: 0, max: 8 },
        TextSetter::Padding | TextSetter::Margin(_) => Constraint::Length {
            min: Length::from_emu(0),
            max: Length::from_emu(i32::MAX as i64),
        },
        TextSetter::Columns => Constraint::Int { min: 1, max: 16 },
        TextSetter::Kern => Constraint::Int {
            min: 0,
            max: 400_000,
        },
        TextSetter::Spacing => Constraint::Number {
            min: -4000.0,
            max: 4000.0,
        },
        TextSetter::Indent => Constraint::Length {
            min: Length::from_emu(-51_206_400),
            max: Length::from_emu(51_206_400),
        },
        TextSetter::MarginLeft | TextSetter::MarginRight => Constraint::Length {
            min: Length::from_emu(0),
            max: Length::from_emu(51_206_400),
        },
        TextSetter::SpaceBefore | TextSetter::SpaceAfter => Constraint::Length {
            min: Length::from_emu(0),
            max: Length::from_emu(20_116_800),
        },
        TextSetter::Style(ShapeKey::Opacity | ShapeKey::LineOpacity) => {
            drawing_constraint(DrawingKey::Opacity)
        },
        TextSetter::Drawing(key) => drawing_constraint(key),
        _ => Constraint::None,
    }
}

const fn text_entry(spec: PropSpec, setter: TextSetter) -> crate::registry::Entry<TextSetter> {
    use crate::registry::{Access, Entry};
    Entry {
        spec,
        access: Access::Set(setter),
        constraint: text_constraint(setter),
        clear: !matches!(setter, TextSetter::Text),
    }
}

/// A `link` or `tooltip` write entry: settable, and given at creation where
/// the element is added; an empty `link` (or `none`) removes the action.
const fn click_entry<S: Copy>(spec: PropSpec, setter: S) -> crate::registry::Entry<S> {
    use crate::registry::{Access, Constraint, Entry};
    Entry {
        spec,
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear: true,
    }
}

/// A run's `link` or `tooltip`: settable only, as runs are not added.
const fn run_click_entry(spec: PropSpec, setter: TextSetter) -> crate::registry::Entry<TextSetter> {
    use crate::registry::{Access, Constraint, Entry};
    Entry {
        spec,
        access: Access::Set(setter),
        constraint: Constraint::None,
        clear: true,
    }
}

const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    spec
}

/// The setters of `image`, `fillRect` and `srcRect`.
const PICTURE_SETTERS: [TextSetter; 3] = [
    TextSetter::Picture(PicturePart::Image),
    TextSetter::Picture(PicturePart::FillRect),
    TextSetter::Picture(PicturePart::SourceRect),
];

/// The setters of `textOutline`, `textOutline.color`, `textOutline.width`,
/// `superscript` and `subscript`.
const GLYPH_SETTERS: [TextSetter; 5] = [
    TextSetter::TextOutline(OutlinePart::Whole),
    TextSetter::TextOutline(OutlinePart::Color),
    TextSetter::TextOutline(OutlinePart::Width),
    TextSetter::Script(30_000),
    TextSetter::Script(-25_000),
];

/// The write-only spec of each of [`GLYPH_SETTERS`].
const GLYPH_SPECS: [PropSpec; 5] = [
    write_only("textOutline", ValueType::Text),
    write_only("textOutline.color", ValueType::Text),
    write_only("textOutline.width", ValueType::Text),
    write_only("superscript", ValueType::Bool),
    write_only("subscript", ValueType::Bool),
];

/// The keys at the end of the run table that are only assigned.
const RUN_WRITE_ONLY: usize = 4;
const RUN_WRITE_COUNT: usize = RUN_FIELDS.len() + RUN_WRITE_ONLY;
const fn run_write_entries() -> [crate::registry::Entry<TextSetter>; RUN_WRITE_COUNT] {
    use crate::registry::Entry;
    let mut entries = [Entry::read(RUN_FIELDS[0]); RUN_WRITE_COUNT];
    let mut index = 0;
    while index < RUN_FIELDS.len() {
        let spec = RUN_FIELDS[index];
        entries[index] = if index == RunKey::FontLatin as usize {
            text_add_entry(spec, TextSetter::FontLatin)
        } else if index == RunKey::Size as usize {
            text_add_entry(spec, TextSetter::Size)
        } else if index == RunKey::Bold as usize {
            text_add_entry(spec, TextSetter::Bold)
        } else if index == RunKey::Italic as usize {
            text_add_entry(spec, TextSetter::Italic)
        } else if index == RunKey::Color as usize {
            text_add_entry(spec, TextSetter::Color)
        } else if index == RunKey::Underline as usize {
            text_add_entry(spec, TextSetter::Underline)
        } else if index == RunKey::Strike as usize {
            text_add_entry(spec, TextSetter::Strike)
        } else if index == RunKey::FontEa as usize {
            text_add_entry(spec, TextSetter::FontEa)
        } else if index == RunKey::FontCs as usize {
            text_add_entry(spec, TextSetter::FontCs)
        } else if index == RunKey::Lang as usize {
            text_add_entry(spec, TextSetter::Lang)
        } else if index == RunKey::Spacing as usize {
            text_add_entry(spec, TextSetter::Spacing)
        } else if index == RunKey::Kern as usize {
            text_add_entry(spec, TextSetter::Kern)
        } else if index == RunKey::Highlight as usize {
            text_add_entry(spec, TextSetter::Highlight)
        } else if index == RunKey::Cap as usize {
            text_add_entry(spec, TextSetter::Cap)
        } else if index == RunKey::TextFill as usize {
            text_add_entry(spec, TextSetter::TextFill)
        } else if index >= RunKey::TextOutline as usize
            && index <= RunKey::TextOutlineWidth as usize
        {
            text_add_entry(spec, GLYPH_SETTERS[index - RunKey::TextOutline as usize])
        } else if index == RunKey::Baseline as usize {
            text_add_entry(spec, TextSetter::Baseline)
        } else if index == RunKey::Link as usize {
            run_click_entry(spec, TextSetter::Click(ClickKey::Link))
        } else if index == RunKey::Tooltip as usize {
            run_click_entry(spec, TextSetter::Click(ClickKey::Tooltip))
        } else {
            Entry::read(spec)
        };
        index += 1;
    }
    entries[RUN_FIELDS.len()] =
        text_add_entry(write_only("text", ValueType::Text), TextSetter::Text);
    entries[RUN_FIELDS.len() + 1] =
        text_add_entry(write_only("font", ValueType::Text), TextSetter::Font);
    entries[RUN_FIELDS.len() + 2] = text_add_entry(GLYPH_SPECS[3], GLYPH_SETTERS[3]);
    entries[RUN_FIELDS.len() + 3] = text_add_entry(GLYPH_SPECS[4], GLYPH_SETTERS[4]);
    entries
}
/// OfficeCLI's run aliases of writable properties (`run.json`).
const RUN_WRITE_ALIASES: [crate::registry::Alias; 4] = {
    use crate::registry::Alias;
    let font = RUN_FIELDS.len() + 1;
    [
        Alias {
            name: "fontname",
            entry: font,
        },
        Alias {
            name: "fontFamily",
            entry: font,
        },
        Alias {
            name: "font.name",
            entry: font,
        },
        Alias {
            name: "textGradient",
            entry: RunKey::TextFill as usize,
        },
    ]
};
pub(super) const RUN_WRITE_TABLE: crate::registry::Table<TextSetter, RUN_WRITE_COUNT, 4> =
    crate::registry::Table::new(run_write_entries(), RUN_WRITE_ALIASES);
pub(crate) static RUN_CAPABILITY_PROPS: &[PropSpec] =
    &keys::extend::<{ RUN_WRITE_COUNT + keys::TEXT.len() - 2 }>(
        &RUN_WRITE_TABLE.readable(),
        RUN_FIELDS.len(),
        keys::TEXT,
    );

pub(super) static RUN_PROPS: &[PropSpec] = RUN_CAPABILITY_PROPS.split_at(RUN_FIELDS.len()).0;

const PARAGRAPH_WRITE_COUNT: usize = PARAGRAPH_PROPS.len() + 12;
const fn paragraph_write_entries() -> [crate::registry::Entry<TextSetter>; PARAGRAPH_WRITE_COUNT] {
    use crate::registry::Entry;
    let mut entries = [Entry::read(PARAGRAPH_PROPS[0]); PARAGRAPH_WRITE_COUNT];
    let mut index = 0;
    while index < PARAGRAPH_PROPS.len() {
        let spec = PARAGRAPH_PROPS[index];
        use ParagraphKey as Key;
        entries[index] = match Key::ALL[index] {
            Key::Align => text_add_entry(spec, TextSetter::Align),
            Key::Size => text_add_entry(spec, TextSetter::Size),
            Key::Level => text_add_entry(spec, TextSetter::Level),
            Key::MarginLeft => text_add_entry(spec, TextSetter::MarginLeft),
            Key::MarginRight => text_add_entry(spec, TextSetter::MarginRight),
            Key::Indent => text_add_entry(spec, TextSetter::Indent),
            Key::List => text_add_entry(spec, TextSetter::List),
            Key::Lang => text_add_entry(spec, TextSetter::ParagraphLang),
            Key::Tabs => text_add_entry(spec, TextSetter::Tabs),
            Key::LineSpacing => text_add_entry(spec, TextSetter::ParagraphSpacing),
            Key::Direction | Key::SpaceBefore | Key::SpaceAfter => Entry::read(spec),
        };
        index += 1;
    }
    let base = PARAGRAPH_PROPS.len();
    entries[base] = text_add_entry(write_only("text", ValueType::Text), TextSetter::Text);
    entries[base + 1] = text_add_entry(write_only("bold", ValueType::Bool), TextSetter::Bold);
    entries[base + 2] = text_add_entry(write_only("italic", ValueType::Bool), TextSetter::Italic);
    entries[base + 3] = text_add_entry(write_only("color", DRAWING_COLOR), TextSetter::Color);
    entries[base + 4] = text_add_entry(write_only("font", ValueType::Text), TextSetter::Font);
    entries[base + 5] = text_add_entry(
        write_only("underline", ValueType::Token(&UNDERLINE)),
        TextSetter::Underline,
    );
    entries[base + 6] = text_add_entry(
        write_only("strike", ValueType::Token(&STRIKE)),
        TextSetter::Strike,
    );
    let mut i = 0;
    while i < GLYPH_SPECS.len() {
        entries[base + 7 + i] = text_add_entry(GLYPH_SPECS[i], GLYPH_SETTERS[i]);
        i += 1;
    }
    entries
}
/// OfficeCLI's paragraph aliases of writable properties (`paragraph.json`).
const PARAGRAPH_WRITE_ALIASES: [crate::registry::Alias; 5] = [
    crate::registry::Alias {
        name: "bullet",
        entry: ParagraphKey::List as usize,
    },
    crate::registry::Alias {
        name: "tablist",
        entry: ParagraphKey::Tabs as usize,
    },
    crate::registry::Alias {
        name: "lang.latin",
        entry: ParagraphKey::Lang as usize,
    },
    crate::registry::Alias {
        name: "alignment",
        entry: ParagraphKey::Align as usize,
    },
    crate::registry::Alias {
        name: "halign",
        entry: ParagraphKey::Align as usize,
    },
];
pub(super) static PARAGRAPH_WRITE_TABLE: crate::registry::Table<
    TextSetter,
    PARAGRAPH_WRITE_COUNT,
    5,
> = crate::registry::Table::new(paragraph_write_entries(), PARAGRAPH_WRITE_ALIASES);
pub(crate) static PARAGRAPH_CAPABILITY_PROPS: &[PropSpec] = &PARAGRAPH_WRITE_TABLE.readable();
pub(super) static PARAGRAPH_READ_PROPS: &[PropSpec] =
    PARAGRAPH_CAPABILITY_PROPS.split_at(PARAGRAPH_PROPS.len()).0;

const CELL_WRITE_COUNT: usize = CELL_PROPS.len() + 17;
const fn cell_write_entries() -> [crate::registry::Entry<TextSetter>; CELL_WRITE_COUNT] {
    use litchi_pptx::opened::CellMargin;
    let mut entries = [text_entry(CELL_PROPS[0], TextSetter::Fill); CELL_WRITE_COUNT];
    entries[CellKey::Valign as usize] =
        text_entry(CELL_PROPS[CellKey::Valign as usize], TextSetter::Valign);
    entries[CellKey::PaddingLeft as usize] = text_entry(
        CELL_PROPS[CellKey::PaddingLeft as usize],
        TextSetter::Margin(CellMargin::Left),
    );
    entries[CellKey::PaddingRight as usize] = text_entry(
        CELL_PROPS[CellKey::PaddingRight as usize],
        TextSetter::Margin(CellMargin::Right),
    );
    entries[CellKey::PaddingTop as usize] = text_entry(
        CELL_PROPS[CellKey::PaddingTop as usize],
        TextSetter::Margin(CellMargin::Top),
    );
    entries[CellKey::PaddingBottom as usize] = text_entry(
        CELL_PROPS[CellKey::PaddingBottom as usize],
        TextSetter::Margin(CellMargin::Bottom),
    );
    let mut i = CellKey::Colspan as usize;
    while i < CELL_PROPS.len() {
        entries[i] = crate::registry::Entry::read(CELL_PROPS[i]);
        i += 1;
    }
    entries[CellKey::Wrap as usize] =
        text_entry(CELL_PROPS[CellKey::Wrap as usize], TextSetter::Wrap);
    entries[CellKey::Direction as usize] = text_entry(
        CELL_PROPS[CellKey::Direction as usize],
        TextSetter::Direction,
    );
    entries[CellKey::LineSpacing as usize] = text_entry(
        CELL_PROPS[CellKey::LineSpacing as usize],
        TextSetter::LineSpacing,
    );
    entries[CellKey::SpaceBefore as usize] = text_entry(
        CELL_PROPS[CellKey::SpaceBefore as usize],
        TextSetter::SpaceBefore,
    );
    entries[CellKey::SpaceAfter as usize] = text_entry(
        CELL_PROPS[CellKey::SpaceAfter as usize],
        TextSetter::SpaceAfter,
    );
    use litchi_pptx::table::CellEdge;
    let borders = [
        None,
        Some(CellEdge::Left),
        Some(CellEdge::Right),
        Some(CellEdge::Top),
        Some(CellEdge::Bottom),
        Some(CellEdge::DownDiagonal),
        Some(CellEdge::UpDiagonal),
    ];
    let mut edge = 0;
    while edge < borders.len() {
        let i = CellKey::BorderAll as usize + edge;
        entries[i] = text_entry(CELL_PROPS[i], TextSetter::Border(borders[edge]));
        edge += 1;
    }
    entries[CellKey::TextDirection as usize] = text_entry(
        CELL_PROPS[CellKey::TextDirection as usize],
        TextSetter::BodyDirection,
    );
    entries[CellKey::Baseline as usize] =
        text_entry(CELL_PROPS[CellKey::Baseline as usize], TextSetter::Baseline);
    entries[CellKey::Opacity as usize] = text_entry(
        CELL_PROPS[CellKey::Opacity as usize],
        TextSetter::CellOpacity,
    );
    entries[CellKey::Bevel as usize] =
        text_entry(CELL_PROPS[CellKey::Bevel as usize], TextSetter::CellBevel);
    entries[CellKey::Image as usize] =
        text_entry(CELL_PROPS[CellKey::Image as usize], PICTURE_SETTERS[0]);
    let base = CELL_PROPS.len();
    entries[base] = text_entry(write_only("text", ValueType::Text), TextSetter::Text);
    entries[base + 1] = text_entry(write_only("bold", ValueType::Bool), TextSetter::Bold);
    entries[base + 2] = text_entry(write_only("italic", ValueType::Bool), TextSetter::Italic);
    entries[base + 3] = text_entry(write_only("size", FONT_SIZE), TextSetter::Size);
    entries[base + 4] = text_entry(write_only("color", DRAWING_COLOR), TextSetter::Color);
    entries[base + 5] = text_entry(write_only("font", ValueType::Text), TextSetter::Font);
    entries[base + 6] = text_entry(
        write_only("align", ValueType::Token(&ALIGN)),
        TextSetter::Align,
    );
    entries[base + 7] = text_entry(
        write_only("underline", ValueType::Token(&UNDERLINE)),
        TextSetter::Underline,
    );
    entries[base + 8] = text_entry(
        write_only("strike", ValueType::Token(&STRIKE)),
        TextSetter::Strike,
    );
    entries[base + 9] = text_entry(write_only("padding", EXTENT), TextSetter::Padding);
    let mut i = 0;
    while i < GLYPH_SPECS.len() {
        entries[base + 12 + i] = text_entry(GLYPH_SPECS[i], GLYPH_SETTERS[i]);
        i += 1;
    }
    let mut i = 0;
    while i < 4 {
        let (index, spec) = if i < 2 {
            let index = CellKey::Colspan as usize + i;
            (index, CELL_PROPS[index])
        } else {
            (
                base + 8 + i,
                write_only(["merge.right", "merge.down"][i - 2], ValueType::Int),
            )
        };
        entries[index] = crate::registry::Entry {
            spec,
            access: crate::registry::Access::Set(TextSetter::Span(i as u8)),
            constraint: crate::registry::Constraint::Int {
                min: 1,
                max: if i == 2 { 65534 } else { 65535 },
            },
            clear: false,
        };
        i += 1;
    }
    entries
}
/// OfficeCLI's table-cell aliases of writable properties
/// (`table-cell.json`).
const CELL_WRITE_ALIASES: [crate::registry::Alias; 23] = {
    use crate::registry::Alias;
    const BASE: usize = CELL_PROPS.len();
    const fn alias(name: &'static str, entry: usize) -> Alias {
        Alias { name, entry }
    }
    [
        alias("border", CellKey::BorderAll as usize),
        alias("background", CellKey::Fill as usize),
        alias("shd", CellKey::Fill as usize),
        alias("shading", CellKey::Fill as usize),
        alias("margin.bottom", CellKey::PaddingBottom as usize),
        alias("font.bold", BASE + 1),
        alias("font.italic", BASE + 2),
        alias("font.size", BASE + 3),
        alias("fontsize", BASE + 3),
        alias("font.color", BASE + 4),
        alias("font.name", BASE + 5),
        alias("font.latin", BASE + 5),
        alias("alignment", BASE + 6),
        alias("halign", BASE + 6),
        alias("font.underline", BASE + 7),
        alias("strikethrough", BASE + 8),
        alias("font.strike", BASE + 8),
        alias("margin", BASE + 9),
        alias("fill.opacity", CellKey::Opacity as usize),
        alias("fill.alpha", CellKey::Opacity as usize),
        alias("alpha", CellKey::Opacity as usize),
        alias("cell3D", CellKey::Bevel as usize),
        alias("imageFill", CellKey::Image as usize),
    ]
};
pub(super) static CELL_WRITE_TABLE: crate::registry::Table<TextSetter, CELL_WRITE_COUNT, 23> =
    crate::registry::Table::new(cell_write_entries(), CELL_WRITE_ALIASES);
pub(crate) static CELL_CAPABILITY_PROPS: &[PropSpec] = &CELL_WRITE_TABLE.readable();
pub(super) static CELL_READ_PROPS: &[PropSpec] = CELL_CAPABILITY_PROPS.split_at(CELL_PROPS.len()).0;
const SHAPE_WRITE_COUNT: usize = SHAPE_PROPS.len() + 1;
const fn shape_write_entries() -> [crate::registry::Entry<ShapeSetter>; SHAPE_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut text_spec = PropSpec::new("text", ValueType::Text);
    text_spec.access.get = false;
    let text = Entry {
        spec: text_spec,
        access: Access::SetAndAdd(ShapeSetter::Text),
        constraint: Constraint::None,
        clear: true,
    };
    let mut entries = [text; SHAPE_WRITE_COUNT];
    let mut index = 0;
    while index < SHAPE_PROPS.len() {
        entries[index] = Entry::read(SHAPE_PROPS[index]);
        let setter = if index == ShapeKey::X as usize {
            Some(ShapeSetter::X)
        } else if index == ShapeKey::Y as usize {
            Some(ShapeSetter::Y)
        } else if index == ShapeKey::Width as usize {
            Some(ShapeSetter::Width)
        } else if index == ShapeKey::Height as usize {
            Some(ShapeSetter::Height)
        } else if index == ShapeKey::Font as usize {
            Some(ShapeSetter::Format(TextSetter::Font))
        } else if index == ShapeKey::FontLatin as usize {
            Some(ShapeSetter::Format(TextSetter::FontLatin))
        } else if index == ShapeKey::Size as usize {
            Some(ShapeSetter::Format(TextSetter::Size))
        } else if index == ShapeKey::Bold as usize {
            Some(ShapeSetter::Format(TextSetter::Bold))
        } else if index == ShapeKey::Italic as usize {
            Some(ShapeSetter::Format(TextSetter::Italic))
        } else if index == ShapeKey::Color as usize {
            Some(ShapeSetter::Format(TextSetter::Color))
        } else if index == ShapeKey::Align as usize {
            Some(ShapeSetter::Format(TextSetter::Align))
        } else if index == ShapeKey::Underline as usize {
            Some(ShapeSetter::Format(TextSetter::Underline))
        } else if index == ShapeKey::Strike as usize {
            Some(ShapeSetter::Format(TextSetter::Strike))
        } else if index == ShapeKey::FontEa as usize {
            Some(ShapeSetter::Format(TextSetter::FontEa))
        } else if index == ShapeKey::FontCs as usize {
            Some(ShapeSetter::Format(TextSetter::FontCs))
        } else if index == ShapeKey::Lang as usize {
            Some(ShapeSetter::Format(TextSetter::Lang))
        } else if index == ShapeKey::Spacing as usize {
            Some(ShapeSetter::Format(TextSetter::Spacing))
        } else if index == ShapeKey::Kern as usize {
            Some(ShapeSetter::Format(TextSetter::Kern))
        } else if index == ShapeKey::Highlight as usize {
            Some(ShapeSetter::Format(TextSetter::Highlight))
        } else if index == ShapeKey::Cap as usize {
            Some(ShapeSetter::Format(TextSetter::Cap))
        } else if index == ShapeKey::Indent as usize {
            Some(ShapeSetter::Format(TextSetter::Indent))
        } else if index == ShapeKey::MarginLeft as usize {
            Some(ShapeSetter::Format(TextSetter::MarginLeft))
        } else if index == ShapeKey::MarginRight as usize {
            Some(ShapeSetter::Format(TextSetter::MarginRight))
        } else if index == ShapeKey::Direction as usize {
            Some(ShapeSetter::Format(TextSetter::Direction))
        } else if index == ShapeKey::LineSpacing as usize {
            Some(ShapeSetter::Format(TextSetter::LineSpacing))
        } else if index == ShapeKey::SpaceBefore as usize {
            Some(ShapeSetter::Format(TextSetter::SpaceBefore))
        } else if index == ShapeKey::SpaceAfter as usize {
            Some(ShapeSetter::Format(TextSetter::SpaceAfter))
        } else if index == ShapeKey::List as usize {
            Some(ShapeSetter::Format(TextSetter::List))
        } else if index == ShapeKey::BodyAnchor as usize {
            Some(ShapeSetter::Format(TextSetter::BodyAnchor))
        } else if index == ShapeKey::BodyDirection as usize {
            Some(ShapeSetter::Format(TextSetter::BodyDirection))
        } else if index == ShapeKey::Wrap as usize {
            Some(ShapeSetter::Format(TextSetter::Wrap))
        } else if index == ShapeKey::Columns as usize {
            Some(ShapeSetter::Format(TextSetter::Columns))
        } else if index == ShapeKey::Insets as usize {
            Some(ShapeSetter::Format(TextSetter::Insets))
        } else if index == ShapeKey::AutoFit as usize {
            Some(ShapeSetter::Format(TextSetter::AutoFit))
        } else if index == ShapeKey::FontScale as usize {
            Some(ShapeSetter::Format(TextSetter::FontScale))
        } else if index == ShapeKey::LineReduction as usize {
            Some(ShapeSetter::Format(TextSetter::LineReduction))
        } else if index == ShapeKey::TextWarp as usize {
            Some(ShapeSetter::Format(TextSetter::TextWarp))
        } else if index >= ShapeKey::Image as usize && index <= ShapeKey::SourceRect as usize {
            Some(ShapeSetter::Format(
                PICTURE_SETTERS[index - ShapeKey::Image as usize],
            ))
        } else if index == ShapeKey::TextFill as usize {
            Some(ShapeSetter::Format(TextSetter::TextFill))
        } else if index >= ShapeKey::TextOutline as usize && index <= ShapeKey::Subscript as usize {
            Some(ShapeSetter::Format(
                GLYPH_SETTERS[index - ShapeKey::TextOutline as usize],
            ))
        } else if index == ShapeKey::Rotation as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::Rotation,
            )))
        } else if index == ShapeKey::FlipH as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(DrawingKey::FlipH)))
        } else if index == ShapeKey::FlipV as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(DrawingKey::FlipV)))
        } else if index == ShapeKey::Line as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(DrawingKey::Line)))
        } else if index == ShapeKey::LineWidth as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::LineWidth,
            )))
        } else if index == ShapeKey::LineDash as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::LineDash,
            )))
        } else if index == ShapeKey::LineCap as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::LineCap,
            )))
        } else if index == ShapeKey::LineJoin as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::LineJoin,
            )))
        } else if index == ShapeKey::MiterLimit as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::MiterLimit,
            )))
        } else if index == ShapeKey::Compound as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::Compound,
            )))
        } else if index == ShapeKey::LineAlign as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::LineAlign,
            )))
        } else if index == ShapeKey::HeadEnd as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::HeadEnd,
            )))
        } else if index == ShapeKey::TailEnd as usize {
            Some(ShapeSetter::Format(TextSetter::Drawing(
                DrawingKey::TailEnd,
            )))
        } else if index >= ShapeKey::Opacity as usize && index <= ShapeKey::Material as usize {
            Some(ShapeSetter::Format(TextSetter::Style(ShapeKey::ALL[index])))
        } else if index == ShapeKey::Link as usize {
            Some(ShapeSetter::Click(ClickKey::Link))
        } else if index == ShapeKey::Tooltip as usize {
            Some(ShapeSetter::Click(ClickKey::Tooltip))
        } else {
            None
        };
        if let Some(setter) = setter {
            // Text boxes take their formatting at creation too:
            // the native add and the body formatting stage in one edit.
            entries[index].access = Access::SetAndAdd(setter);
            if let ShapeSetter::Format(text) = setter {
                entries[index].clear = !matches!(text, TextSetter::Drawing(_));
                entries[index].constraint = text_constraint(text);
            }
            if matches!(
                setter,
                ShapeSetter::X | ShapeSetter::Y | ShapeSetter::Width | ShapeSetter::Height
            ) {
                entries[index].constraint = bounds_constraint(SHAPE_PROPS[index].name, 1);
            }
        }
        index += 1;
    }
    entries[ShapeKey::Fill as usize] = Entry {
        spec: SHAPE_PROPS[ShapeKey::Fill as usize],
        access: Access::SetAndAdd(ShapeSetter::Format(TextSetter::ShapeFill)),
        constraint: Constraint::NotEmpty,
        clear: true,
    };
    entries[ShapeKey::Name as usize] = Entry {
        spec: SHAPE_PROPS[ShapeKey::Name as usize],
        access: Access::Add(ShapeSetter::Name),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries[ShapeKey::Adjustments as usize] = Entry {
        spec: SHAPE_PROPS[ShapeKey::Adjustments as usize],
        access: Access::SetAndAdd(ShapeSetter::Format(TextSetter::Adjustments)),
        constraint: Constraint::NotEmpty,
        clear: true,
    };
    entries[ShapeKey::Geometry as usize] = Entry {
        spec: SHAPE_PROPS[ShapeKey::Geometry as usize],
        access: Access::SetAndAdd(ShapeSetter::Format(TextSetter::Geometry)),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries
}
/// OfficeCLI's shape aliases of writable properties (`shape.json`): the
/// corpus scripts size shapes with `w`/`h` and set `fontSize`.
const SHAPE_ALIAS_COUNT: usize = 18;
const SHAPE_WRITE_ALIASES: [crate::registry::Alias; SHAPE_ALIAS_COUNT] = {
    const fn alias(name: &'static str, entry: ShapeKey) -> crate::registry::Alias {
        crate::registry::Alias {
            name,
            entry: entry as usize,
        }
    }
    [
        alias("line.gradient", ShapeKey::LineGradient),
        alias("lineColor", ShapeKey::Line),
        alias("left", ShapeKey::X),
        alias("top", ShapeKey::Y),
        alias("w", ShapeKey::Width),
        alias("h", ShapeKey::Height),
        alias("fontSize", ShapeKey::Size),
        alias("font.size", ShapeKey::Size),
        alias("preset", ShapeKey::Geometry),
        alias("shape", ShapeKey::Geometry),
        alias("bevelTop", ShapeKey::Bevel),
        alias("extrusion", ShapeKey::Depth),
        alias("3dDepth", ShapeKey::Depth),
        alias("3d.depth", ShapeKey::Depth),
        alias("lightRig", ShapeKey::Lighting),
        alias("wordArt", ShapeKey::TextWarp),
        alias("textGradient", ShapeKey::TextFill),
        alias("imageFill", ShapeKey::Image),
    ]
};
const SHAPE_DEFINITIONS: crate::registry::Table<ShapeSetter, SHAPE_WRITE_COUNT, SHAPE_ALIAS_COUNT> =
    crate::registry::Table::new(shape_write_entries(), SHAPE_WRITE_ALIASES);
// Shapes and placeholders share one read table. The last three entries
// are the two placeholder-only fields and the write-only text assignment.
static SHAPE_FIELDS: &[PropSpec] = &keys::extend::<{ SHAPE_WRITE_COUNT + keys::TEXT.len() }>(
    &super::frame::properties::<SHAPE_WRITE_COUNT>(Shape, &SHAPE_DEFINITIONS.readable()),
    SHAPE_PROPS.len(),
    keys::TEXT,
);
pub(crate) const SHAPE_READ_PROPS: &[PropSpec] = SHAPE_FIELDS.split_at(SHAPE_PROPS.len()).0;

/// The schema export's per-property aliases of shapes, paragraphs and runs.
pub(crate) const SHAPE_PROP_ALIASES: &[crate::registry::PropAlias] =
    &SHAPE_DEFINITIONS.prop_aliases();
pub(crate) const PARAGRAPH_PROP_ALIASES: &[crate::registry::PropAlias] =
    &PARAGRAPH_WRITE_TABLE.prop_aliases();
pub(crate) const CELL_PROP_ALIASES: &[crate::registry::PropAlias] =
    &CELL_WRITE_TABLE.prop_aliases();
pub(crate) const RUN_PROP_ALIASES: &[crate::registry::PropAlias] = &RUN_WRITE_TABLE.prop_aliases();

// Only schema and capability consumers need the two different add
// policies. Keep one shared projection of each for the whole process.
pub(super) static SHAPE_CAPABILITY_PROPS: std::sync::LazyLock<Vec<PropSpec>> =
    std::sync::LazyLock::new(|| {
        let mut props = SHAPE_FIELDS.to_vec();
        props.drain(props.len() - 3..props.len() - 1);
        // The short form of the shape's effects is only ever assigned.
        let mut animation = write_only("animation", ValueType::Text);
        animation.access.set = true;
        props.push(animation);
        props
    });
pub(super) static PLACEHOLDER_CAPABILITY_PROPS: std::sync::LazyLock<Vec<PropSpec>> =
    std::sync::LazyLock::new(|| {
        let mut props = SHAPE_FIELDS.to_vec();
        props[ShapeKey::Id as usize].raw = true;
        props[ShapeKey::Zorder as usize] = SHAPE_PROPS[ShapeKey::Zorder as usize];
        for prop in &mut props {
            prop.access.add = matches!(prop.name, "phType" | "text");
        }
        props
    });

pub(super) const fn const_eq(left: &str, right: &str) -> bool {
    let (left, right) = (left.as_bytes(), right.as_bytes());
    if left.len() != right.len() {
        return false;
    }
    let mut index = 0;
    while index < left.len() {
        if left[index] != right[index] {
            return false;
        }
        index += 1;
    }
    true
}

/// A new placeholder's keys: its type, required, and text.
#[derive(Clone, Copy)]
pub(super) enum PlaceholderSetter {
    Kind,
    Text,
}
pub(super) const PLACEHOLDER_ADD_TABLE: crate::registry::Table<PlaceholderSetter, 2, 1> =
    crate::registry::Table::new(
        [
            crate::registry::Entry {
                spec: PropSpec::new("phType", ValueType::Token(&PLACEHOLDER_TYPE)),
                access: crate::registry::Access::Add(PlaceholderSetter::Kind),
                constraint: crate::registry::Constraint::None,
                clear: false,
            },
            crate::registry::Entry {
                spec: PropSpec::new("text", ValueType::Text),
                access: crate::registry::Access::Add(PlaceholderSetter::Text),
                constraint: crate::registry::Constraint::None,
                clear: false,
            },
        ],
        [crate::registry::Alias {
            name: "type",
            entry: 0,
        }],
    );
#[derive(Clone, Copy)]
pub(super) enum SlideProperty {
    Layout,
    Name,
    Hidden,
    /// Speaker-notes text; set only, routed before slide metadata.
    Notes,
    Background,
    AdvanceTime,
    AdvanceClick,
    /// The slide's direct transition, OfficeCLI's shorthand.
    Transition,
    /// OfficeCLI's `title` shorthand on add: the title placeholder's text.
    Title,
    /// OfficeCLI's `text` shorthand on add: the body placeholder's text.
    Text,
}
pub(super) const SLIDE_WRITE_COUNT: usize = SLIDE_PROPS.len() + 3;
const fn slide_write_entries() -> [crate::registry::Entry<SlideProperty>; SLIDE_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(SLIDE_PROPS[0]); SLIDE_WRITE_COUNT];
    let mut index = 0;
    while index < SLIDE_PROPS.len() {
        entries[index] = Entry::read(SLIDE_PROPS[index]);
        index += 1;
    }
    // Settable: the slide's layout relationship.
    entries[0] = Entry {
        spec: SLIDE_PROPS[0],
        access: Access::SetAndAdd(SlideProperty::Layout),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries[2] = Entry {
        spec: SLIDE_PROPS[2],
        access: Access::SetAndAdd(SlideProperty::Name),
        constraint: Constraint::None,
        clear: true,
    };
    entries[3] = Entry {
        spec: SLIDE_PROPS[3],
        access: Access::SetAndAdd(SlideProperty::Hidden),
        constraint: Constraint::None,
        clear: false,
    };
    entries[SLIDE_PROPS.len()] = Entry {
        spec: write_only("notes", ValueType::Text),
        access: Access::Set(SlideProperty::Notes),
        constraint: Constraint::None,
        clear: true,
    };
    entries[SlideKey::Background as usize] = Entry {
        spec: SLIDE_PROPS[SlideKey::Background as usize],
        access: Access::SetAndAdd(SlideProperty::Background),
        constraint: Constraint::None,
        clear: true,
    };
    let mut field = 1;
    while field < 4 {
        let index = SlideKey::Background as usize + field;
        entries[index] = Entry {
            spec: SLIDE_PROPS[index],
            access: Access::Set(SlideProperty::Background),
            constraint: background_constraint(field),
            clear: false,
        };
        field += 1;
    }
    entries[SlideKey::AdvanceTime as usize] = Entry {
        spec: SLIDE_PROPS[SlideKey::AdvanceTime as usize],
        access: Access::SetAndAdd(SlideProperty::AdvanceTime),
        constraint: Constraint::Int {
            min: 0,
            max: litchi_pptx::transition::MAX_MS as i64,
        },
        clear: true,
    };
    entries[SlideKey::AdvanceClick as usize] = Entry {
        spec: SLIDE_PROPS[SlideKey::AdvanceClick as usize],
        access: Access::SetAndAdd(SlideProperty::AdvanceClick),
        constraint: Constraint::None,
        clear: false,
    };
    entries[SlideKey::Transition as usize] = Entry {
        spec: SLIDE_PROPS[SlideKey::Transition as usize],
        access: Access::SetAndAdd(SlideProperty::Transition),
        constraint: Constraint::None,
        clear: true,
    };
    // Add only, as OfficeCLI: afterwards the placeholders hold the text.
    entries[SLIDE_PROPS.len() + 1] = Entry {
        spec: write_only("title", ValueType::Text),
        access: Access::Add(SlideProperty::Title),
        constraint: Constraint::None,
        clear: false,
    };
    entries[SLIDE_PROPS.len() + 2] = Entry {
        spec: write_only("text", ValueType::Text),
        access: Access::Add(SlideProperty::Text),
        constraint: Constraint::None,
        clear: false,
    };
    entries
}
pub(super) static SLIDE_WRITE_TABLE: Properties<SlideProperty, SLIDE_WRITE_COUNT, 0> =
    Properties::new(slide_write_entries(), []);

/// Speaker-notes assignments: the text, which null clears, and the reading
/// direction and language of all of it, which the paragraphs and runs of the
/// notes report.
pub(super) static NOTES_WRITE_TABLE: crate::registry::Table<TextSetter, 3, 1> =
    crate::registry::Table::new(
        [
            notes_entry(NOTES_PROPS[0], TextSetter::Text),
            notes_entry(
                write_only("direction", ValueType::Token(&DIRECTION)),
                TextSetter::Direction,
            ),
            notes_entry(write_only("lang", ValueType::Text), TextSetter::Lang),
        ],
        [crate::registry::Alias {
            name: "dir",
            entry: 1,
        }],
    );
const fn notes_entry(spec: PropSpec, setter: TextSetter) -> crate::registry::Entry<TextSetter> {
    crate::registry::Entry {
        spec,
        access: crate::registry::Access::SetAndAdd(setter),
        constraint: text_constraint(setter),
        clear: true,
    }
}
pub(crate) static NOTES_CAPABILITY_PROPS: &[PropSpec] = &NOTES_WRITE_TABLE.readable();

/// Legacy comment assignments.
#[derive(Clone, Copy)]
pub(super) enum CommentSetter {
    Text,
    Author,
    Initials,
    Date,
    X,
    Y,
    /// The reading direction of the text (`add` only):
    /// `rtl` prefixes a right-to-left mark, as OfficeCLI does, since
    /// `p:cm` has no direction attribute.
    Direction,
}
const COMMENT_WRITE_COUNT: usize = COMMENT_PROPS.len() + 1;
const fn comment_write_entries() -> [crate::registry::Entry<CommentSetter>; COMMENT_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(COMMENT_PROPS[0]); COMMENT_WRITE_COUNT];
    let mut index = 0;
    while index < COMMENT_PROPS.len() {
        let spec = COMMENT_PROPS[index];
        // Author, initials and date are settable.
        let access = if index == CommentKey::Text as usize {
            Some(Access::SetAndAdd(CommentSetter::Text))
        } else if index == CommentKey::Author as usize {
            Some(Access::SetAndAdd(CommentSetter::Author))
        } else if index == CommentKey::Initials as usize {
            Some(Access::SetAndAdd(CommentSetter::Initials))
        } else if index == CommentKey::Date as usize {
            Some(Access::SetAndAdd(CommentSetter::Date))
        } else if index == CommentKey::X as usize {
            Some(Access::SetAndAdd(CommentSetter::X))
        } else if index == CommentKey::Y as usize {
            Some(Access::SetAndAdd(CommentSetter::Y))
        } else {
            None
        };
        entries[index] = match access {
            Some(access) => Entry {
                spec,
                access,
                constraint: if index == CommentKey::Author as usize {
                    Constraint::NotEmpty
                } else {
                    Constraint::None
                },
                clear: false,
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    entries[COMMENT_PROPS.len()] = Entry {
        spec: write_only("direction", ValueType::Token(&DIRECTION)),
        access: Access::Add(CommentSetter::Direction),
        constraint: Constraint::None,
        clear: false,
    };
    entries
}
pub(super) const COMMENT_WRITE_TABLE: crate::registry::Table<
    CommentSetter,
    COMMENT_WRITE_COUNT,
    1,
> = crate::registry::Table::new(
    comment_write_entries(),
    [crate::registry::Alias {
        name: "dir",
        entry: COMMENT_PROPS.len(),
    }],
);
pub(crate) const COMMENT_CAPABILITY_PROPS: &[PropSpec] = &COMMENT_WRITE_TABLE.readable();

/// Modern comment and reply assignments.
#[derive(Clone, Copy)]
pub(super) enum ModernSetter {
    Text,
    Author,
    Initials,
    Created,
    /// The thread's resolution (threads only).
    Resolved,
    /// The thread a new comment replies to (`add` only).
    Parent,
}
const fn modern_comment_write_entries()
-> [crate::registry::Entry<ModernSetter>; MODERN_COMMENT_PROPS.len()] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(MODERN_COMMENT_PROPS[0]); MODERN_COMMENT_PROPS.len()];
    let mut index = 0;
    while index < MODERN_COMMENT_PROPS.len() {
        let spec = MODERN_COMMENT_PROPS[index];
        let access = match ModernCommentKey::ALL[index] {
            ModernCommentKey::Text => Some(Access::SetAndAdd(ModernSetter::Text)),
            ModernCommentKey::Author => Some(Access::SetAndAdd(ModernSetter::Author)),
            ModernCommentKey::Initials => Some(Access::SetAndAdd(ModernSetter::Initials)),
            ModernCommentKey::Created => Some(Access::SetAndAdd(ModernSetter::Created)),
            ModernCommentKey::Resolved => Some(Access::SetAndAdd(ModernSetter::Resolved)),
            ModernCommentKey::Parent => Some(Access::Add(ModernSetter::Parent)),
            _ => None,
        };
        entries[index] = match access {
            Some(access) => Entry {
                spec,
                access,
                constraint: if matches!(
                    ModernCommentKey::ALL[index],
                    ModernCommentKey::Author | ModernCommentKey::Parent
                ) {
                    Constraint::NotEmpty
                } else {
                    Constraint::None
                },
                clear: false,
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    entries
}
pub(super) const MODERN_COMMENT_WRITE_TABLE: crate::registry::Table<
    ModernSetter,
    { MODERN_COMMENT_PROPS.len() },
    0,
> = crate::registry::Table::new(modern_comment_write_entries(), []);
pub(crate) const MODERN_COMMENT_CAPABILITY_PROPS: &[PropSpec] =
    &MODERN_COMMENT_WRITE_TABLE.readable();

const fn reply_write_entries() -> [crate::registry::Entry<ModernSetter>; REPLY_PROPS.len()] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(REPLY_PROPS[0]); REPLY_PROPS.len()];
    let mut index = 0;
    while index < REPLY_PROPS.len() {
        let spec = REPLY_PROPS[index];
        let setter = match ReplyKey::ALL[index] {
            ReplyKey::Text => Some(ModernSetter::Text),
            ReplyKey::Author => Some(ModernSetter::Author),
            ReplyKey::Initials => Some(ModernSetter::Initials),
            ReplyKey::Created => Some(ModernSetter::Created),
            _ => None,
        };
        entries[index] = match setter {
            Some(setter) => Entry {
                spec,
                access: Access::Set(setter),
                constraint: if matches!(ReplyKey::ALL[index], ReplyKey::Author) {
                    Constraint::NotEmpty
                } else {
                    Constraint::None
                },
                clear: false,
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    entries
}
pub(super) const REPLY_WRITE_TABLE: crate::registry::Table<ModernSetter, { REPLY_PROPS.len() }, 0> =
    crate::registry::Table::new(reply_write_entries(), []);
pub(crate) const REPLY_CAPABILITY_PROPS: &[PropSpec] = &REPLY_WRITE_TABLE.readable();

/// Picture insertion assignments (`add` only).
#[derive(Clone, Copy)]
pub(super) enum PictureSetter {
    /// A shadow or glow, as shapes have.
    Effect(ShapeKey),
    Drawing(DrawingKey),
    Src,
    Name,
    /// The alternative text (`cNvPr@descr`).
    Alt,
    X,
    Y,
    Width,
    Height,
    /// The click action.
    Click(ClickKey),
}
static CONNECTOR_PRESETS: Tokens = Tokens::new(
    "connector preset",
    &[
        "straightConnector1",
        "bentConnector3",
        "curvedConnector3",
        "bentConnector4",
        "bentConnector5",
        "curvedConnector4",
        "curvedConnector5",
        "line",
    ],
    &[
        ("bentconnector2", 1),
        ("curve", 2),
        ("curved", 2),
        ("curvedconnector2", 2),
        ("elbow", 1),
        ("straight", 0),
    ],
);

static SIDES: Tokens = Tokens::new(
    "connection side",
    &["top", "left", "bottom", "right", "center"],
    &[],
);
pub(super) static CONNECTOR_PROPS: &[PropSpec] = &{
    let mut out = [FRAME_PROPS[0]; FRAME_PROPS.len() + 18];
    let mut i = 0;
    while i < FRAME_PROPS.len() {
        out[i] = FRAME_PROPS[i];
        i += 1;
    }
    out[FrameKey::Id as usize].raw = false;
    let outline = [
        ShapeKey::Line,
        ShapeKey::LineWidth,
        ShapeKey::LineDash,
        ShapeKey::LineJoin,
        ShapeKey::MiterLimit,
        ShapeKey::HeadEnd,
        ShapeKey::TailEnd,
    ];
    let mut j = 0;
    while j < outline.len() {
        out[i + j] = SHAPE_PROPS[outline[j] as usize];
        j += 1;
    }
    out[i].name = "color";
    i += outline.len();
    out[i] = PropSpec::new("shape", ValueType::Token(&CONNECTOR_PRESETS));
    out[i + 1] = PropSpec::new("startShape", ValueType::Int);
    out[i + 2] = PropSpec::new("startIdx", ValueType::Int);
    out[i + 3] = PropSpec::new("endShape", ValueType::Int);
    out[i + 4] = PropSpec::new("endIdx", ValueType::Int);
    out[i + 5] = write_only("from", ValueType::Text);
    out[i + 6] = write_only("to", ValueType::Text);
    out[i + 7] = write_only("fromIdx", ValueType::Int);
    out[i + 8] = write_only("toIdx", ValueType::Int);
    out[i + 9] = write_only("fromSide", ValueType::Token(&SIDES));
    out[i + 10] = write_only("toSide", ValueType::Token(&SIDES));
    super::frame::properties::<{ FRAME_PROPS.len() + 18 }>(Connector, &out)
};

static BLIP_COMPRESSION: Tokens = Tokens::new(
    "picture compression",
    &["email", "screen", "print", "hqprint", "none"],
    &[],
);
pub(super) const PICTURE_PROPS: &[PropSpec] = &{
    let mut props = [PropSpec::new("crop", ValueType::Text); LINKED_FRAME_PROPS.len() + 11];
    let mut i = 0;
    while i < LINKED_FRAME_PROPS.len() {
        props[i] = LINKED_FRAME_PROPS[i];
        i += 1;
    }
    props[i + 1] = PropSpec::new("cropLeft", ValueType::Number);
    props[i + 2] = PropSpec::new("cropTop", ValueType::Number);
    props[i + 3] = PropSpec::new("cropRight", ValueType::Number);
    props[i + 4] = PropSpec::new("cropBottom", ValueType::Number);
    props[i + 5] = PropSpec::new("opacity", ValueType::Number);
    props[i + 6] = PropSpec::new("brightness", ValueType::Number);
    props[i + 7] = PropSpec::new("contrast", ValueType::Number);
    props[i + 8] = PropSpec::new("compressionState", ValueType::Token(&BLIP_COMPRESSION));
    props[i + 9] = PropSpec::new("shadow", ValueType::Text);
    props[i + 10] = PropSpec::new("glow", ValueType::Text);
    props
};
const PICTURE_WRITE_COUNT: usize = PICTURE_PROPS.len() + 1;
const fn picture_write_entries() -> [crate::registry::Entry<PictureSetter>; PICTURE_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(PICTURE_PROPS[0]); PICTURE_WRITE_COUNT];
    let mut index = 0;
    while index < PICTURE_PROPS.len() {
        let spec = PICTURE_PROPS[index];
        let setter = if index == LinkedFrameKey::Name as usize {
            Some(PictureSetter::Name)
        } else if index == LinkedFrameKey::Alt as usize {
            Some(PictureSetter::Alt)
        } else if index == LinkedFrameKey::X as usize {
            Some(PictureSetter::X)
        } else if index == LinkedFrameKey::Y as usize {
            Some(PictureSetter::Y)
        } else if index == LinkedFrameKey::Width as usize {
            Some(PictureSetter::Width)
        } else if index == LinkedFrameKey::Height as usize {
            Some(PictureSetter::Height)
        } else if index == LinkedFrameKey::Rotation as usize {
            Some(PictureSetter::Drawing(DrawingKey::Rotation))
        } else if index == LinkedFrameKey::FlipH as usize {
            Some(PictureSetter::Drawing(DrawingKey::FlipH))
        } else if index == LinkedFrameKey::FlipV as usize {
            Some(PictureSetter::Drawing(DrawingKey::FlipV))
        } else if index == LINKED_FRAME_PROPS.len() {
            Some(PictureSetter::Drawing(DrawingKey::Crop))
        } else if index == LINKED_FRAME_PROPS.len() + 9 {
            Some(PictureSetter::Effect(ShapeKey::Shadow))
        } else if index == LINKED_FRAME_PROPS.len() + 10 {
            Some(PictureSetter::Effect(ShapeKey::Glow))
        } else if index >= LINKED_FRAME_PROPS.len() + 5 {
            Some(PictureSetter::Drawing(
                match index - LINKED_FRAME_PROPS.len() {
                    5 => DrawingKey::Opacity,
                    6 => DrawingKey::Brightness,
                    7 => DrawingKey::Contrast,
                    _ => DrawingKey::Compression,
                },
            ))
        } else if index > LINKED_FRAME_PROPS.len() {
            Some(PictureSetter::Drawing(DrawingKey::CropSide(
                index - LINKED_FRAME_PROPS.len() - 1,
            )))
        } else {
            None
        };
        entries[index] = if index == LinkedFrameKey::Link as usize {
            click_entry(spec, PictureSetter::Click(ClickKey::Link))
        } else if index == LinkedFrameKey::Tooltip as usize {
            click_entry(spec, PictureSetter::Click(ClickKey::Tooltip))
        } else {
            match setter {
                Some(setter) => Entry {
                    spec,
                    // Pictures are named at creation only, as in OfficeCLI;
                    // their frame, alternative text and image are also set.
                    access: if matches!(setter, PictureSetter::Name) {
                        Access::Add(setter)
                    } else {
                        Access::SetAndAdd(setter)
                    },
                    constraint: match setter {
                        PictureSetter::Drawing(key) => drawing_constraint(key),
                        _ => bounds_constraint(spec.name, 1),
                    },
                    clear: matches!(setter, PictureSetter::Alt | PictureSetter::Effect(_)),
                },
                None => Entry::read(spec),
            }
        };
        index += 1;
    }
    entries[PICTURE_PROPS.len()] = Entry {
        spec: write_only("src", ValueType::Text),
        access: Access::SetAndAdd(PictureSetter::Src),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries
}
pub(super) const PICTURE_WRITE_TABLE: crate::registry::Table<
    PictureSetter,
    PICTURE_WRITE_COUNT,
    3,
> = crate::registry::Table::new(
    picture_write_entries(),
    [
        crate::registry::Alias {
            name: "path",
            entry: PICTURE_PROPS.len(),
        },
        crate::registry::Alias {
            name: "altText",
            entry: LinkedFrameKey::Alt as usize,
        },
        crate::registry::Alias {
            name: "description",
            entry: LinkedFrameKey::Alt as usize,
        },
    ],
);
pub(crate) static PICTURE_CAPABILITY_PROPS: &[PropSpec] =
    &super::frame::properties::<PICTURE_WRITE_COUNT>(Picture, &PICTURE_WRITE_TABLE.readable());

/// Equation assignments: `latex`, `omml` or `mtef` (one of them) and the
/// position and size of its frame; `add` also takes the text size, and
/// `progId` (`Equation.DSMT4`) to add an OLE equation object.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum EquationSetter {
    Latex,
    Omml,
    Mtef,
    ProgId,
    /// `x`, `y`, `width` and `height`.
    Axis(usize),
    Size,
}
const EQUATION_WRITE_COUNT: usize = EQUATION_PROPS.len() + 1;
const fn equation_write_entries() -> [crate::registry::Entry<EquationSetter>; EQUATION_WRITE_COUNT]
{
    use crate::registry::{Access, Constraint, Entry};
    const fn content(spec: PropSpec, setter: EquationSetter) -> Entry<EquationSetter> {
        Entry {
            spec,
            access: Access::SetAndAdd(setter),
            constraint: Constraint::NotEmpty,
            clear: false,
        }
    }
    const fn creation(spec: PropSpec, setter: EquationSetter) -> Entry<EquationSetter> {
        Entry {
            spec,
            access: Access::Add(setter),
            constraint: Constraint::None,
            clear: false,
        }
    }
    const fn axis(key: EquationKey, axis: usize) -> Entry<EquationSetter> {
        let spec = EQUATION_PROPS[key as usize];
        Entry {
            spec,
            access: Access::SetAndAdd(EquationSetter::Axis(axis)),
            constraint: bounds_constraint(spec.name, 1),
            clear: false,
        }
    }
    [
        content(
            EQUATION_PROPS[EquationKey::Latex as usize],
            EquationSetter::Latex,
        ),
        content(
            EQUATION_PROPS[EquationKey::Omml as usize],
            EquationSetter::Omml,
        ),
        if cfg!(all(feature = "pptx-math", not(feature = "equation"))) {
            Entry::read(EQUATION_PROPS[EquationKey::Mtef as usize])
        } else {
            content(
                EQUATION_PROPS[EquationKey::Mtef as usize],
                EquationSetter::Mtef,
            )
        },
        if cfg!(all(feature = "pptx-math", not(feature = "equation"))) {
            Entry::read(EQUATION_PROPS[EquationKey::ProgId as usize])
        } else {
            creation(
                EQUATION_PROPS[EquationKey::ProgId as usize],
                EquationSetter::ProgId,
            )
        },
        Entry::read(EQUATION_PROPS[EquationKey::Error as usize]),
        Entry::read(EQUATION_PROPS[EquationKey::Id as usize]),
        axis(EquationKey::X, 0),
        axis(EquationKey::Y, 1),
        axis(EquationKey::Width, 2),
        axis(EquationKey::Height, 3),
        creation(write_only("size", FONT_SIZE), EquationSetter::Size),
    ]
}
pub(super) const EQUATION_WRITE_TABLE: crate::registry::Table<
    EquationSetter,
    EQUATION_WRITE_COUNT,
    0,
> = crate::registry::Table::new(equation_write_entries(), []);
pub(crate) const EQUATION_CAPABILITY_PROPS: &[PropSpec] = &EQUATION_WRITE_TABLE.readable();

/// Group assignments: its click action.
const fn group_write_entries() -> [crate::registry::Entry<ClickKey>; LINKED_FRAME_PROPS.len()] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(LINKED_FRAME_PROPS[0]); LINKED_FRAME_PROPS.len()];
    let mut index = 0;
    while index < LINKED_FRAME_PROPS.len() {
        let spec = LINKED_FRAME_PROPS[index];
        entries[index] = if index == LinkedFrameKey::Link as usize {
            Entry {
                spec,
                access: Access::SetAndAdd(ClickKey::Link),
                constraint: Constraint::None,
                clear: true,
            }
        } else if index == LinkedFrameKey::Tooltip as usize {
            Entry {
                spec,
                access: Access::SetAndAdd(ClickKey::Tooltip),
                constraint: Constraint::None,
                clear: true,
            }
        } else {
            Entry::read(spec)
        };
        index += 1;
    }
    entries
}
pub(super) const GROUP_WRITE_TABLE: crate::registry::Table<
    ClickKey,
    { LINKED_FRAME_PROPS.len() },
    0,
> = crate::registry::Table::new(group_write_entries(), []);
/// The keys above, then `keepAspect`, `ungroup` and `shapes`.
const GROUP_COUNT: usize = LINKED_FRAME_PROPS.len() + 3;
pub(crate) static GROUP_CAPABILITY_PROPS: &[PropSpec] = &{
    let base = GROUP_WRITE_TABLE.readable();
    let mut props = [write_only("keepAspect", ValueType::Bool); GROUP_COUNT];
    let mut i = 0;
    while i < base.len() {
        props[i] = base[i];
        i += 1;
    }
    props[i + 1] = write_only("ungroup", ValueType::Bool);
    props[i + 1].access.set = true;
    props[i + 2] = write_only("shapes", ValueType::List);
    props[i + 2].access.add = true;
    super::frame::properties::<GROUP_COUNT>(Group, &props)
};
pub(crate) const SLIDE_READ_PROPS: &[PropSpec] =
    SLIDE_WRITE_TABLE.props.split_at(SLIDE_PROPS.len()).0;
pub(crate) const SLIDE_CAPABILITY_PROPS: &[PropSpec] = &SLIDE_WRITE_TABLE.props;

/// Chart assignments: `add` builds a chart, `set` edits the
/// title, legend, categories and category-axis title of an existing one.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum ChartSetter {
    Name,
    X,
    Y,
    Width,
    Height,
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    Data,
    AxisTitle,
    /// A formatting key ([`crate::format::chart::FORMAT_PROPS`]).
    Format(crate::format::chart::FormatKey),
    /// `series{N}`, by its zero-based number.
    Numbered(u8),
    /// `series{N}.name`, `.values` or `.color`, by the zero-based number.
    Dotted(u8, crate::format::chart::SeriesField),
}
const CHART_FORMAT_START: usize = CHART_PROPS.len() + 2;
const CHART_NUMBERED_START: usize = CHART_FORMAT_START + crate::format::chart::FORMAT_PROPS.len();
const CHART_DOTTED_START: usize =
    CHART_NUMBERED_START + crate::format::chart::NUMBERED_SERIES_PROPS.len();
const CHART_WRITE_COUNT: usize =
    CHART_DOTTED_START + crate::format::chart::DOTTED_SERIES_PROPS.len();
const fn chart_write_entries() -> [crate::registry::Entry<ChartSetter>; CHART_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(CHART_PROPS[0]); CHART_WRITE_COUNT];
    let mut index = 0;
    while index < CHART_PROPS.len() {
        let spec = CHART_PROPS[index];
        let access = if index == ChartKey::Name as usize {
            Some(Access::Add(ChartSetter::Name))
        } else if index == ChartKey::X as usize {
            Some(Access::SetAndAdd(ChartSetter::X))
        } else if index == ChartKey::Y as usize {
            Some(Access::SetAndAdd(ChartSetter::Y))
        } else if index == ChartKey::Width as usize {
            Some(Access::SetAndAdd(ChartSetter::Width))
        } else if index == ChartKey::Height as usize {
            Some(Access::SetAndAdd(ChartSetter::Height))
        } else if index == ChartKey::ChartType as usize {
            Some(Access::SetAndAdd(ChartSetter::ChartType))
        } else if index == ChartKey::Title as usize {
            Some(Access::SetAndAdd(ChartSetter::Title))
        } else if index == ChartKey::Legend as usize {
            Some(Access::SetAndAdd(ChartSetter::Legend))
        } else if index == ChartKey::Categories as usize {
            Some(Access::SetAndAdd(ChartSetter::Categories))
        } else if index == ChartKey::CatTitle as usize {
            Some(Access::SetAndAdd(ChartSetter::CatTitle))
        } else {
            None
        };
        entries[index] = match access {
            Some(access) => Entry {
                spec,
                access,
                constraint: bounds_constraint(spec.name, 1),
                clear: index == ChartKey::Title as usize || index == ChartKey::CatTitle as usize,
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    entries[CHART_PROPS.len()] = Entry {
        spec: write_only("data", ValueType::Text),
        access: Access::SetAndAdd(ChartSetter::Data),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries[CHART_PROPS.len() + 1] = Entry {
        spec: write_only("axisTitle", ValueType::Text),
        access: Access::SetAndAdd(ChartSetter::AxisTitle),
        constraint: Constraint::None,
        clear: true,
    };
    let mut format = 0;
    while format < crate::format::chart::FORMAT_PROPS.len() {
        let (key, spec) = crate::format::chart::FORMAT_PROPS[format];
        entries[CHART_FORMAT_START + format] = Entry {
            spec,
            access: Access::SetAndAdd(ChartSetter::Format(key)),
            constraint: Constraint::None,
            clear: false,
        };
        format += 1;
    }
    let mut number = 0;
    while number < crate::format::chart::NUMBERED_SERIES_PROPS.len() {
        entries[CHART_NUMBERED_START + number] = Entry {
            spec: crate::format::chart::NUMBERED_SERIES_PROPS[number],
            access: Access::SetAndAdd(ChartSetter::Numbered(number as u8)),
            constraint: Constraint::NotEmpty,
            clear: false,
        };
        number += 1;
    }
    let mut dotted = 0;
    while dotted < crate::format::chart::DOTTED_SERIES_PROPS.len() {
        let field = crate::format::chart::SERIES_FIELDS[dotted % 3];
        let setter = ChartSetter::Dotted((dotted / 3) as u8, field);
        entries[CHART_DOTTED_START + dotted] = Entry {
            spec: crate::format::chart::DOTTED_SERIES_PROPS[dotted],
            // A series' name, values and color are also settable on the
            // chart (OfficeCLI's chart-level `set`).
            access: Access::SetAndAdd(setter),
            constraint: Constraint::NotEmpty,
            clear: false,
        };
        dotted += 1;
    }
    entries
}
const _: () = assert!(
    CHART_WRITE_COUNT <= crate::format::chart::MAX_TABLE,
    "chart adds track assignments in an Assigned set"
);
/// The first formatting key of [`CHART_WRITE_TABLE`].
pub(super) const CHART_FORMAT_INDEX: usize = CHART_FORMAT_START;
pub(super) static CHART_WRITE_TABLE: crate::format::chart::ChartTable<
    ChartSetter,
    CHART_WRITE_COUNT,
    10,
> = {
    let mut table =
        crate::format::chart::chart_table(chart_write_entries(), &[], CHART_FORMAT_START);
    // Fold the two frame properties into the chart table at compile time.
    table.props = super::frame::properties(Chart, &table.props);
    table
};
pub(crate) const CHART_CAPABILITY_PROPS: &[PropSpec] = &CHART_WRITE_TABLE.props;

/// Frame edits own name and alt. Keep the original chart-only admission
/// for those keys (name on add, neither on set).
pub(super) fn chart_assignment(
    key: &str,
) -> crate::Result<(usize, crate::registry::Entry<ChartSetter>)> {
    let (i, entry) = CHART_WRITE_TABLE.resolve(key)?;
    let entry = if i == ChartKey::Name as usize {
        const { chart_write_entries()[ChartKey::Name as usize] }
    } else if i == ChartKey::Alt as usize {
        const { chart_write_entries()[ChartKey::Alt as usize] }
    } else {
        entry
    };
    Ok((i, entry))
}

pub(crate) const SERIES_CAPABILITY_PROPS: &[PropSpec] = SERIES_PROPS;

pub(crate) use crate::format::chart::axis::PROPS as AXIS_CAPABILITY_PROPS;

/// SmartArt assignments: `add` authors a graphic from a text
/// outline with a layout; `set` rebuilds it with another layout or outline.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum SmartArtSetter {
    Name,
    X,
    Y,
    Width,
    Height,
    Layout,
    Text,
}
const SMARTART_WRITE_COUNT: usize = SMARTART_PROPS.len() + 1;
const fn smartart_write_entries() -> [crate::registry::Entry<SmartArtSetter>; SMARTART_WRITE_COUNT]
{
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(SMARTART_PROPS[0]); SMARTART_WRITE_COUNT];
    let mut index = 0;
    while index < SMARTART_PROPS.len() {
        let spec = SMARTART_PROPS[index];
        let access = if index == SmartArtKey::Name as usize {
            Some(Access::Add(SmartArtSetter::Name))
        } else if index == SmartArtKey::X as usize {
            Some(Access::Add(SmartArtSetter::X))
        } else if index == SmartArtKey::Y as usize {
            Some(Access::Add(SmartArtSetter::Y))
        } else if index == SmartArtKey::Width as usize {
            Some(Access::Add(SmartArtSetter::Width))
        } else if index == SmartArtKey::Height as usize {
            Some(Access::Add(SmartArtSetter::Height))
        } else if index == SmartArtKey::Layout as usize {
            Some(Access::SetAndAdd(SmartArtSetter::Layout))
        } else {
            None
        };
        entries[index] = match access {
            Some(access) => Entry {
                spec,
                access,
                constraint: if index == SmartArtKey::Layout as usize {
                    Constraint::NotEmpty
                } else {
                    bounds_constraint(spec.name, 1)
                },
                clear: false,
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    entries[SMARTART_PROPS.len()] = Entry {
        spec: write_only("text", ValueType::Text),
        access: Access::SetAndAdd(SmartArtSetter::Text),
        constraint: Constraint::None,
        clear: false,
    };
    entries
}
pub(super) const SMARTART_WRITE_TABLE: crate::registry::Table<
    SmartArtSetter,
    SMARTART_WRITE_COUNT,
    0,
> = crate::registry::Table::new(smartart_write_entries(), []);
pub(crate) const SMARTART_CAPABILITY_PROPS: &[PropSpec] = &SMARTART_WRITE_TABLE.readable();

/// SmartArt node assignments: the node's text.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum NodeSetter {
    Text,
}
const NODE_WRITE_COUNT: usize = NODE_PROPS.len() + 1;
const fn node_write_entries() -> [crate::registry::Entry<NodeSetter>; NODE_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(NODE_PROPS[0]); NODE_WRITE_COUNT];
    entries[NODE_PROPS.len()] = Entry {
        spec: write_only("text", ValueType::Text),
        access: Access::SetAndAdd(NodeSetter::Text),
        constraint: Constraint::None,
        clear: false,
    };
    entries
}
pub(super) const NODE_WRITE_TABLE: crate::registry::Table<NodeSetter, NODE_WRITE_COUNT, 0> =
    crate::registry::Table::new(node_write_entries(), []);
pub(crate) const NODE_CAPABILITY_PROPS: &[PropSpec] = &NODE_WRITE_TABLE.readable();

/// Theme assignments: every theme property is settable; the
/// setter is the key it writes.
const fn theme_write_entries() -> [crate::registry::Entry<ThemeKey>; THEME_FIELDS.len()] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(THEME_FIELDS[0]); THEME_FIELDS.len()];
    let mut index = 0;
    while index < THEME_FIELDS.len() {
        let key = ThemeKey::ALL[index];
        entries[index] = Entry {
            spec: THEME_FIELDS[index],
            access: Access::Set(key),
            constraint: if matches!(key, ThemeKey::Name) {
                Constraint::NotEmpty
            } else {
                Constraint::None
            },
            clear: false,
        };
        index += 1;
    }
    entries
}
/// OfficeCLI's theme aliases (`theme.json`).
const THEME_WRITE_ALIASES: [crate::registry::Alias; 14] = {
    use crate::registry::Alias;
    const fn alias(name: &'static str, key: ThemeKey) -> Alias {
        Alias {
            name,
            entry: key as usize,
        }
    }
    [
        alias("dark1", ThemeKey::Dark1),
        alias("light1", ThemeKey::Light1),
        alias("dark2", ThemeKey::Dark2),
        alias("light2", ThemeKey::Light2),
        alias("hlink", ThemeKey::Hyperlink),
        alias("folhlink", ThemeKey::FollowedHyperlink),
        alias("majorFont", ThemeKey::HeadingFont),
        alias("major", ThemeKey::HeadingFont),
        alias("minorFont", ThemeKey::BodyFont),
        alias("minor", ThemeKey::BodyFont),
        alias("majorFont.ea", ThemeKey::HeadingFontEastAsian),
        alias("majorFont.cs", ThemeKey::HeadingFontComplexScript),
        alias("minorFont.ea", ThemeKey::BodyFontEastAsian),
        alias("minorFont.cs", ThemeKey::BodyFontComplexScript),
    ]
};
pub(super) static THEME_WRITE_TABLE: Properties<ThemeKey, { THEME_FIELDS.len() }, 14> =
    Properties::new(theme_write_entries(), THEME_WRITE_ALIASES);
pub(crate) static THEME_CAPABILITY_PROPS: &[PropSpec] = &THEME_WRITE_TABLE.props;
pub(super) use THEME_CAPABILITY_PROPS as THEME_PROPS;

const fn background_constraint(field: usize) -> crate::registry::Constraint {
    use crate::registry::Constraint;
    match field {
        2 => Constraint::Int { min: 1, max: 500 },
        3 => Constraint::Int { min: 0, max: 100 },
        _ => Constraint::None,
    }
}
/// A catalog entry's write table: `name` (index 0 of its read table) is
/// settable.
const fn named_write_entries<const N: usize>(
    props: &[PropSpec],
) -> [crate::registry::Entry<()>; N] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(props[0]); N];
    let mut index = 0;
    while index < N {
        entries[index] = Entry::read(props[index]);
        index += 1;
    }
    entries[0] = Entry {
        spec: props[0],
        access: Access::Set(()),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    let mut field = 0;
    while field < 4 {
        let index = N - 4 + field;
        entries[index] = Entry {
            spec: props[index],
            access: Access::Set(()),
            constraint: background_constraint(field),
            clear: field == 0,
        };
        field += 1;
    }
    entries
}
pub(super) static MASTER_WRITE_TABLE: Properties<(), { MASTER_PROPS.len() }, 0> =
    Properties::new(named_write_entries(MASTER_PROPS), []);
pub(crate) const MASTER_CAPABILITY_PROPS: &[PropSpec] = &MASTER_WRITE_TABLE.props;
pub(super) static LAYOUT_WRITE_TABLE: Properties<(), { LAYOUT_PROPS.len() }, 0> =
    Properties::new(named_write_entries(LAYOUT_PROPS), []);
pub(crate) const LAYOUT_CAPABILITY_PROPS: &[PropSpec] = &LAYOUT_WRITE_TABLE.props;

/// Table insertion assignments: OfficeCLI's `add --type
/// table` keys Litchi authors: `rows`, `cols`, `data`, `name` and the frame.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum TableSetter {
    Border(u8),
    ColWidths,
    RowHeight,
    Name,
    Style,
    Rows,
    Cols,
    X,
    Y,
    Width,
    Height,
    Data,
    /// An `a:tblPr` style switch, by its position in [`TABLE_SWITCHES`].
    Switch(u8),
    Fill(u8),
}

/// Table style switches in [`TableSetter::Switch`] order.
pub(super) const TABLE_SWITCHES: [TableKey; 6] = [
    TableKey::FirstRow,
    TableKey::LastRow,
    TableKey::FirstCol,
    TableKey::LastCol,
    TableKey::BandedRows,
    TableKey::BandedCols,
];
const TABLE_WRITE_COUNT: usize = TABLE_PROPS.len() + 3;
const fn table_write_entries() -> [crate::registry::Entry<TableSetter>; TABLE_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(TABLE_PROPS[0]); TABLE_WRITE_COUNT];
    let mut index = 0;
    while index < TABLE_PROPS.len() {
        let spec = TABLE_PROPS[index];
        let setter = if index == TableKey::Name as usize {
            Some(TableSetter::Name)
        } else if index == TableKey::Rows as usize {
            Some(TableSetter::Rows)
        } else if index == TableKey::Cols as usize {
            Some(TableSetter::Cols)
        } else if index >= TableKey::HorizontalBorder as usize
            && index <= TableKey::BorderAll as usize
        {
            Some(TableSetter::Border(
                (index - TableKey::HorizontalBorder as usize) as u8,
            ))
        } else if index == TableKey::ColWidths as usize {
            Some(TableSetter::ColWidths)
        } else if index == TableKey::RowHeight as usize {
            Some(TableSetter::RowHeight)
        } else if index == TableKey::X as usize {
            Some(TableSetter::X)
        } else if index == TableKey::Y as usize {
            Some(TableSetter::Y)
        } else if index == TableKey::Style as usize {
            Some(TableSetter::Style)
        } else if index == TableKey::Width as usize {
            Some(TableSetter::Width)
        } else if index == TableKey::Height as usize {
            Some(TableSetter::Height)
        } else {
            let mut switch = 0;
            let mut found = None;
            while switch < TABLE_SWITCHES.len() {
                if TABLE_SWITCHES[switch] as usize == index {
                    found = Some(TableSetter::Switch(switch as u8));
                }
                switch += 1;
            }
            found
        };
        entries[index] = match setter {
            Some(setter) => Entry {
                spec,
                access: match setter {
                    TableSetter::Name
                    | TableSetter::Style
                    | TableSetter::Border(_)
                    | TableSetter::Switch(_)
                    | TableSetter::RowHeight
                    | TableSetter::ColWidths => Access::SetAndAdd(setter),
                    _ => Access::Add(setter),
                },
                constraint: match setter {
                    TableSetter::Rows | TableSetter::Cols => Constraint::Int { min: 1, max: 5_000 },
                    TableSetter::Name | TableSetter::ColWidths => Constraint::NotEmpty,
                    TableSetter::RowHeight => bounds_constraint("height", 1),
                    _ => bounds_constraint(spec.name, 1),
                },
                clear: matches!(setter, TableSetter::Border(_)),
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    entries[TABLE_PROPS.len()] = Entry {
        spec: write_only("data", ValueType::Text),
        access: Access::Add(TableSetter::Data),
        constraint: Constraint::None,
        clear: false,
    };
    let mut row = 0;
    while row < 2 {
        entries[TABLE_PROPS.len() + 1 + row] = Entry {
            spec: write_only(["headerFill", "bodyFill"][row], DRAWING_COLOR),
            access: Access::Add(TableSetter::Fill(row as u8)),
            constraint: Constraint::None,
            clear: false,
        };
        row += 1;
    }
    entries
}
pub(super) static TABLE_WRITE_TABLE: Properties<TableSetter, TABLE_WRITE_COUNT, 3> = {
    let mut table = Properties::new(
        table_write_entries(),
        [
            crate::registry::Alias {
                name: "w",
                entry: TableKey::Width as usize,
            },
            crate::registry::Alias {
                name: "h",
                entry: TableKey::Height as usize,
            },
            crate::registry::Alias {
                name: "border",
                entry: TableKey::BorderAll as usize,
            },
        ],
    );
    table.props = super::frame::properties(Table, &table.props);
    table
};
pub(crate) const TABLE_READ_PROPS: &[PropSpec] =
    TABLE_WRITE_TABLE.props.split_at(TABLE_PROPS.len()).0;
pub(crate) const TABLE_CAPABILITY_PROPS: &[PropSpec] = &TABLE_WRITE_TABLE.props;

/// Table row assignments: `height` on `add` and `set`; on
/// `add`, OfficeCLI's `cols` check and `c1`…`c20` seed texts.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum RowSetter {
    Height,
    Cols,
    /// `c{N}`, by its zero-based column.
    Cell(u8),
}
/// The seed-text keys of a new row.
const ROW_CELL_KEYS: [&str; 20] = [
    "c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "c9", "c10", "c11", "c12", "c13", "c14", "c15",
    "c16", "c17", "c18", "c19", "c20",
];
const ROW_WRITE_COUNT: usize = ROW_PROPS.len() + 1 + ROW_CELL_KEYS.len();
const fn row_write_entries() -> [crate::registry::Entry<RowSetter>; ROW_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(ROW_PROPS[0]); ROW_WRITE_COUNT];
    entries[RowKey::Height as usize] = Entry {
        spec: ROW_PROPS[RowKey::Height as usize],
        access: Access::SetAndAdd(RowSetter::Height),
        constraint: Constraint::Length {
            min: crate::value::Length::from_emu(0),
            max: crate::value::Length::from_emu(27_273_042_316_900),
        },
        clear: false,
    };
    entries[ROW_PROPS.len()] = Entry {
        spec: write_only("cols", ValueType::Int),
        access: Access::Add(RowSetter::Cols),
        constraint: Constraint::None,
        clear: false,
    };
    let mut index = 0;
    while index < ROW_CELL_KEYS.len() {
        entries[ROW_PROPS.len() + 1 + index] = Entry {
            spec: write_only(ROW_CELL_KEYS[index], ValueType::Text),
            access: Access::Add(RowSetter::Cell(index as u8)),
            constraint: Constraint::None,
            clear: false,
        };
        index += 1;
    }
    entries
}
pub(super) const ROW_WRITE_TABLE: crate::registry::Table<RowSetter, ROW_WRITE_COUNT, 0> =
    crate::registry::Table::new(row_write_entries(), []);
pub(crate) const ROW_CAPABILITY_PROPS: &[PropSpec] = &ROW_WRITE_TABLE.readable();

/// Table column assignments: `width` on `add` and `set`, seed
/// `text` on `add` (OfficeCLI's `table-column.json`).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum ColumnSetter {
    Width,
    Text,
}
const fn column_write_entries() -> [crate::registry::Entry<ColumnSetter>; 2] {
    use crate::registry::{Access, Constraint, Entry};
    [
        Entry {
            spec: COLUMN_PROPS[0],
            access: Access::SetAndAdd(ColumnSetter::Width),
            constraint: Constraint::Length {
                min: crate::value::Length::from_emu(0),
                max: crate::value::Length::from_emu(27_273_042_316_900),
            },
            clear: false,
        },
        Entry {
            spec: write_only("text", ValueType::Text),
            access: Access::Add(ColumnSetter::Text),
            constraint: Constraint::None,
            clear: false,
        },
    ]
}
pub(super) const COLUMN_WRITE_TABLE: crate::registry::Table<ColumnSetter, 2, 0> =
    crate::registry::Table::new(column_write_entries(), []);
pub(crate) const COLUMN_CAPABILITY_PROPS: &[PropSpec] = &COLUMN_WRITE_TABLE.readable();

/// Hyperlink assignments: `link` (alias `url`) and `tooltip`
/// on `add` and `set`.
const fn hyperlink_write_entries() -> [crate::registry::Entry<HyperlinkKey>; 2] {
    use crate::registry::{Access, Constraint, Entry};
    [
        Entry {
            spec: HYPERLINK_PROPS[0],
            access: Access::SetAndAdd(HyperlinkKey::Link),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: HYPERLINK_PROPS[1],
            access: Access::SetAndAdd(HyperlinkKey::Tooltip),
            constraint: Constraint::None,
            clear: true,
        },
    ]
}
pub(super) const HYPERLINK_WRITE_TABLE: crate::registry::Table<HyperlinkKey, 2, 1> =
    crate::registry::Table::new(
        hyperlink_write_entries(),
        [crate::registry::Alias {
            name: "url",
            entry: 0,
        }],
    );
pub(crate) const HYPERLINK_CAPABILITY_PROPS: &[PropSpec] = &HYPERLINK_WRITE_TABLE.readable();

/// Media picture assignments: `add` embeds a file (`src`)
/// with its poster image (`poster`), a name and a frame.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum MediaSetter {
    Src,
    Poster,
    Name,
    X,
    Y,
    Width,
    Height,
    Playback(Playback),
}

/// How a slide plays a media picture.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Playback {
    TrimStart,
    TrimEnd,
    Volume,
    AutoPlay,
    Loop,
}

/// The playback setting named `key`, its domain and whether `null` clears it.
pub(super) const fn playback(key: &str) -> Option<(Playback, crate::registry::Constraint, bool)> {
    use crate::registry::Constraint;
    let none = Constraint::None;
    Some(if const_eq(key, "trimStart") {
        (Playback::TrimStart, none, true)
    } else if const_eq(key, "trimEnd") {
        (Playback::TrimEnd, none, true)
    } else if const_eq(key, "volume") {
        let percent = Constraint::Number {
            min: 0.0,
            max: 100.0,
        };
        (Playback::Volume, percent, false)
    } else if const_eq(key, "autoPlay") {
        (Playback::AutoPlay, none, false)
    } else if const_eq(key, "loop") {
        (Playback::Loop, none, false)
    } else {
        return None;
    })
}
const MEDIA_WRITE_COUNT: usize = MEDIA_PROPS.len() + 2;
const fn media_write_entries() -> [crate::registry::Entry<MediaSetter>; MEDIA_WRITE_COUNT] {
    use crate::registry::{Access, Constraint, Entry};
    let mut entries = [Entry::read(MEDIA_PROPS[0]); MEDIA_WRITE_COUNT];
    let mut index = 0;
    while index < MEDIA_PROPS.len() {
        let spec = MEDIA_PROPS[index];
        let setter = if index == MediaKey::Name as usize {
            Some(MediaSetter::Name)
        } else if index == MediaKey::X as usize {
            Some(MediaSetter::X)
        } else if index == MediaKey::Y as usize {
            Some(MediaSetter::Y)
        } else if index == MediaKey::Width as usize {
            Some(MediaSetter::Width)
        } else if index == MediaKey::Height as usize {
            Some(MediaSetter::Height)
        } else {
            None
        };
        entries[index] = match (setter, playback(spec.name)) {
            (Some(setter), _) => Entry {
                spec,
                access: Access::Add(setter),
                constraint: bounds_constraint(spec.name, 1),
                clear: false,
            },
            (None, Some((key, constraint, clear))) => Entry {
                spec,
                access: Access::SetAndAdd(MediaSetter::Playback(key)),
                constraint,
                clear,
            },
            (None, None) => Entry::read(spec),
        };
        index += 1;
    }
    entries[MEDIA_PROPS.len()] = Entry {
        spec: write_only("src", ValueType::Text),
        access: Access::Add(MediaSetter::Src),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries[MEDIA_PROPS.len() + 1] = Entry {
        spec: write_only("poster", ValueType::Text),
        access: Access::Add(MediaSetter::Poster),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    entries
}
pub(super) const MEDIA_WRITE_TABLE: crate::registry::Table<MediaSetter, MEDIA_WRITE_COUNT, 2> =
    crate::registry::Table::new(
        media_write_entries(),
        [
            crate::registry::Alias {
                name: "path",
                entry: MEDIA_PROPS.len(),
            },
            crate::registry::Alias {
                name: "autoStart",
                entry: MediaKey::AutoPlay as usize,
            },
        ],
    );
pub(crate) const MEDIA_CAPABILITY_PROPS: &[PropSpec] = &MEDIA_WRITE_TABLE.readable();
