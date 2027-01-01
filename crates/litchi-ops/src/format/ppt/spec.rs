//! The read-side vocabulary of the legacy PowerPoint adapter.
//!
//! The binary reader exposes one presentation catalog, lazily decoded slides,
//! and the native shape tree of each slide.  The table contains the complete
//! shared presentation vocabulary so a known but unimplemented axis is
//! reported as a typed capability gap instead of looking like an unknown
//! path.  Property tables contain only values the native projection answers.

mod chart;
mod connector;
mod media;
mod ole;
mod table;
use crate::Code;
use crate::node::spec::{
    Access, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::value::{ColorContext, LengthSpec, Tokens, ValueType};
pub(super) use chart::CHART_FRAME;
use chart::{CHART_PROPS, SERIES_PROPS};
pub(super) use connector::CONNECTOR_FRAME;
pub(super) use media::MEDIA_FRAME;
use media::MEDIA_PROPS;
pub(super) use ole::OLE_FRAME;
pub(super) use table::TABLE_FRAME;

/// A node kind in a legacy PowerPoint presentation.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(u8)]
#[non_exhaustive]
pub(crate) enum Kind {
    Presentation,
    Slide,
    Shape,
    Placeholder,
    Picture,
    Table,
    Row,
    Cell,
    Chart,
    Group,
    Connector,
    SmartArt,
    Ole,
    Paragraph,
    Run,
    LineBreak,
    Notes,
    Comment,
    Video,
    Audio,
    Media,
    Equation,
    Zoom,
    Model3d,
    SlideMaster,
    SlideLayout,
    Theme,
    ModernComment,
    Reply,
    Hyperlink,
    Animation,
    Series,
    Axis,
    Col,
    NoteSlide,
    NotesMaster,
}

impl Kind {
    /// The unified element kind of this kind.
    #[must_use]
    pub(crate) fn element_kind(self) -> crate::vocab::ElementKind {
        SPEC.elements[self as usize].element
    }
    /// Every kind, in the ordinal order used by [`SPEC`].
    pub(crate) const ALL: &'static [Self] = &[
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
    ];

    pub(crate) const COUNT: usize = Self::ALL.len();

    pub(crate) const fn spec(self) -> &'static ElementSpec<Self> {
        &SPEC.elements[self as usize]
    }

    pub(crate) const fn name(self) -> &'static str {
        self.spec().name()
    }
}

impl ElementKind for Kind {
    const VOCABULARY: &'static Vocabulary = &vocabulary::PRESENTATION;
    const ROOT: Self = Self::Presentation;

    fn from_name(name: &str) -> Option<Self> {
        Some(match name {
            "presentation" => Self::Presentation,
            "slide" => Self::Slide,
            "shape" | "textbox" | "title" => Self::Shape,
            "ph" | "placeholder" => Self::Placeholder,
            "image" | "img" | "pic" | "picture" => Self::Picture,
            "table" => Self::Table,
            "row" | "tr" => Self::Row,
            "cell" | "tc" => Self::Cell,
            "chart" => Self::Chart,
            "group" => Self::Group,
            "connection" | "connector" => Self::Connector,
            "smartart" => Self::SmartArt,
            "embed" | "object" | "ole" | "oleobject" => Self::Ole,
            "p" | "paragraph" => Self::Paragraph,
            "r" | "run" => Self::Run,
            "br" | "linebreak" => Self::LineBreak,
            "notes" => Self::Notes,
            "comment" => Self::Comment,
            "video" => Self::Video,
            "audio" => Self::Audio,
            "media" => Self::Media,
            "equation" | "math" => Self::Equation,
            "slidezoom" | "zoom" => Self::Zoom,
            "3dmodel" | "model3d" => Self::Model3d,
            "layout" | "slidelayout" => Self::SlideLayout,
            "slidemaster" | "slideMaster" => Self::SlideMaster,
            "theme" => Self::Theme,
            "modern-comment" | "moderncomment" | "thread" | "threadedcomment" => {
                Self::ModernComment
            },
            "reply" => Self::Reply,
            "hlink" | "hyperlink" => Self::Hyperlink,
            "animate" | "animation" => Self::Animation,
            "series" => Self::Series,
            "axis" => Self::Axis,
            "col" | "column" => Self::Col,
            "noteslide" => Self::NoteSlide,
            "notesmaster" | "notesMaster" => Self::NotesMaster,
            _ => return None,
        })
    }

    fn name(self) -> &'static str {
        self.name()
    }

    fn public_identity(self, key: &str) -> bool {
        matches!(
            self,
            Self::Shape
                | Self::Placeholder
                | Self::Connector
                | Self::Picture
                | Self::Table
                | Self::Group
                | Self::Chart
        ) && key.eq_ignore_ascii_case("id")
    }

    fn ordinal(self) -> u8 {
        self as u8
    }
}

const fn raw(name: &'static str, ty: ValueType) -> PropSpec {
    PropSpec {
        name,
        ty,
        access: Access::READ,
        raw: true,
        admission: crate::registry::Admission::NONE,
    }
}

const fn length(name: &'static str, ty: LengthSpec) -> PropSpec {
    PropSpec::new(name, ValueType::Length(ty))
}

#[derive(Clone, Copy)]
pub(super) enum DimensionSetter {
    Metadata,
    Preference,
    PhotoAlbum,
    Scheme(usize),
    SlideSize,
    NotesWidth,
    NotesHeight,
    Width,
    Height,
}

const fn dimension(
    name: &'static str,
    setter: DimensionSetter,
) -> crate::registry::Entry<DimensionSetter> {
    use crate::value::Length;
    crate::registry::Entry {
        spec: length(name, LengthSpec::EXTENT),
        access: crate::registry::Access::Set(setter),
        // [MS-PPT] 2.4.2 permits 1 through 56 inches on each side.
        constraint: crate::registry::Constraint::Length {
            min: Length::from_emu(914_400),
            max: Length::from_emu(51_206_400),
        },
        clear: false,
    }
}

pub(super) static ALBUM_LAYOUT: Tokens = Tokens::new(
    "photo album layout",
    &[
        "fitToSlide",
        "onePicture",
        "twoPictures",
        "fourPictures",
        "onePictureAndTitle",
        "twoPicturesAndTitle",
        "fourPicturesAndTitle",
    ],
    &[],
);
pub(super) static ALBUM_FRAME: Tokens = Tokens::new(
    "photo album frame shape",
    &[
        "rectangle",
        "roundedRectangle",
        "beveled",
        "oval",
        "octagon",
        "cross",
        "plaque",
    ],
    &[],
);
pub(super) static PRINT_TARGET: Tokens = Tokens::new(
    "print target",
    &[
        "slides",
        "buildSlides",
        "handouts2",
        "handouts3",
        "handouts6",
        "notes",
        "outline",
        "handouts4",
        "handouts9",
        "handouts1",
    ],
    &[],
);
pub(super) static PRINT_COLOR: Tokens = Tokens::new(
    "print color mode",
    &["blackAndWhite", "grayscale", "color"],
    &[("bw", 0), ("clr", 2), ("gray", 1)],
);
pub(super) const METADATA_KEYS: &[&str] = &[
    "title",
    "subject",
    "author",
    "keywords",
    "description",
    "lastModifiedBy",
    "revisionNumber",
    "created",
    "modified",
    "category",
    "extended.company",
    "extended.manager",
    "extended.template",
    "extended.application",
];
const fn root_property(
    name: &'static str,
    ty: ValueType,
    setter: DimensionSetter,
) -> crate::registry::Entry<DimensionSetter> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::Set(setter),
        constraint: if same_name(name, "firstSlideNum") {
            crate::registry::Constraint::Int { min: 0, max: 9999 }
        } else {
            crate::registry::Constraint::None
        },
        clear: matches!(setter, DimensionSetter::Metadata),
    }
}
pub(super) static SLIDE_SIZE: Tokens = Tokens::new(
    "slide size",
    &[
        "standard",
        "letter",
        "a4",
        "35mm",
        "overhead",
        "banner",
        "custom",
        "widescreen",
        "16:10",
    ],
    &[("16:9", 7), ("4:3", 0)],
);
const fn scheme_color(name: &'static str, index: usize) -> crate::registry::Entry<DimensionSetter> {
    root_property(
        name,
        ValueType::Color(ColorContext::Drawing),
        DimensionSetter::Scheme(index),
    )
}
pub(super) static PRESENTATION_TABLE: crate::registry::Table<DimensionSetter, 53, 0> =
    crate::registry::Table::new(
        [
            crate::registry::Entry::read(PropSpec::new("slideCount", ValueType::Int)),
            dimension("slideWidth", DimensionSetter::Width),
            dimension("slideHeight", DimensionSetter::Height),
            root_property(
                "slideSize",
                ValueType::Token(&SLIDE_SIZE),
                DimensionSetter::SlideSize,
            ),
            dimension("notesWidth", DimensionSetter::NotesWidth),
            dimension("notesHeight", DimensionSetter::NotesHeight),
            root_property(METADATA_KEYS[0], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[1], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[2], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[3], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[4], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[5], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[6], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[7], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[8], ValueType::Text, DimensionSetter::Metadata),
            root_property(METADATA_KEYS[9], ValueType::Text, DimensionSetter::Metadata),
            root_property(
                METADATA_KEYS[10],
                ValueType::Text,
                DimensionSetter::Metadata,
            ),
            root_property(
                METADATA_KEYS[11],
                ValueType::Text,
                DimensionSetter::Metadata,
            ),
            root_property(
                METADATA_KEYS[12],
                ValueType::Text,
                DimensionSetter::Metadata,
            ),
            root_property(
                METADATA_KEYS[13],
                ValueType::Text,
                DimensionSetter::Metadata,
            ),
            root_property("firstSlideNum", ValueType::Int, DimensionSetter::Preference),
            root_property("rtl", ValueType::Bool, DimensionSetter::Preference),
            root_property(
                "direction",
                ValueType::Token(&DIRECTION),
                DimensionSetter::Preference,
            ),
            root_property(
                "print.what",
                ValueType::Token(&PRINT_TARGET),
                DimensionSetter::Preference,
            ),
            root_property(
                "print.colorMode",
                ValueType::Token(&PRINT_COLOR),
                DimensionSetter::Preference,
            ),
            root_property(
                "print.frameSlides",
                ValueType::Bool,
                DimensionSetter::Preference,
            ),
            root_property(
                "print.hiddenSlides",
                ValueType::Bool,
                DimensionSetter::Preference,
            ),
            root_property(
                "print.scaleToFitPaper",
                ValueType::Bool,
                DimensionSetter::Preference,
            ),
            root_property(
                "photoAlbum.enabled",
                ValueType::Bool,
                DimensionSetter::PhotoAlbum,
            ),
            root_property(
                "photoAlbum.useGrayscale",
                ValueType::Bool,
                DimensionSetter::PhotoAlbum,
            ),
            root_property(
                "photoAlbum.hasCaptions",
                ValueType::Bool,
                DimensionSetter::PhotoAlbum,
            ),
            root_property(
                "photoAlbum.layout",
                ValueType::Token(&ALBUM_LAYOUT),
                DimensionSetter::PhotoAlbum,
            ),
            root_property(
                "photoAlbum.frameShape",
                ValueType::Token(&ALBUM_FRAME),
                DimensionSetter::PhotoAlbum,
            ),
            root_property("show.loop", ValueType::Bool, DimensionSetter::Preference),
            root_property(
                "show.animation",
                ValueType::Bool,
                DimensionSetter::Preference,
            ),
            root_property(
                "show.narration",
                ValueType::Bool,
                DimensionSetter::Preference,
            ),
            root_property(
                "show.useTimings",
                ValueType::Bool,
                DimensionSetter::Preference,
            ),
            scheme_color("theme.color.dk1", 0),
            scheme_color("theme.color.lt1", 1),
            scheme_color("theme.color.dk2", 2),
            scheme_color("theme.color.lt2", 3),
            scheme_color("theme.color.accent1", 4),
            scheme_color("theme.color.accent2", 5),
            scheme_color("theme.color.accent3", 6),
            scheme_color("theme.color.accent4", 7),
            scheme_color("theme.color.accent5", 8),
            scheme_color("theme.color.accent6", 9),
            scheme_color("theme.color.hlink", 10),
            scheme_color("theme.color.folHlink", 11),
            crate::registry::Entry::read(PropSpec::new("theme.font.major.latin", ValueType::Text)),
            crate::registry::Entry::read(PropSpec::new("theme.font.minor.latin", ValueType::Text)),
            crate::registry::Entry::read(PropSpec::new(
                "theme.font.major.eastAsia",
                ValueType::Text,
            )),
            crate::registry::Entry::read(PropSpec::new(
                "theme.font.minor.eastAsia",
                ValueType::Text,
            )),
        ],
        [],
    );
static PRESENTATION_PROPS: &[PropSpec] = &PRESENTATION_TABLE.readable();
/// Colors in DrawingML order followed by the four script-specific typefaces.
pub(super) const ROOT_THEME_START: usize =
    PRESENTATION_PROPS.len() - litchi_ppt::theme::COLOR_SLOTS.len() - 4;
pub(super) static ROOT_THEME: &[PropSpec] = PRESENTATION_PROPS.split_at(ROOT_THEME_START).1;

static SPEED: Tokens = Tokens::new("transition speed", &["slow", "medium", "fast"], &[]);
const SLIDE_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("slideNumber", ValueType::Int),
    raw("slideId", ValueType::Int),
    raw("persistId", ValueType::Int),
    PropSpec::new("hidden", ValueType::Bool),
    PropSpec::new("background", ValueType::Text),
    PropSpec::new("background.alpha", ValueType::Int),
    PropSpec::new("background.mode", ValueType::Text),
    PropSpec::new("transition", ValueType::Text),
    PropSpec::new("advanceTime", ValueType::Int),
    PropSpec::new("advanceClick", ValueType::Bool),
    PropSpec::new("transitionSpeed", ValueType::Token(&SPEED)),
    PropSpec::new("notes", ValueType::Text),
    PropSpec::new("layout", ValueType::Text),
    PropSpec::new("layoutType", ValueType::Text),
    PropSpec::new("masterId", ValueType::Int),
    PropSpec::new("title", ValueType::Text),
];

const SHAPE_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    raw("sourceIndex", ValueType::Int),
    PropSpec::new("shapeType", ValueType::Text),
    PropSpec::new("effective.font.latin", RUN_PROPS[0].ty),
    PropSpec::new("effective.size", RUN_PROPS[1].ty),
    PropSpec::new("effective.bold", RUN_PROPS[2].ty),
    PropSpec::new("effective.italic", RUN_PROPS[3].ty),
    PropSpec::new("effective.underline", ValueType::Text),
    PropSpec::new("effective.color", RUN_PROPS[5].ty),
    PropSpec::new("effective.font", RUN_PROPS[6].ty),
    PropSpec::new("effective.font.ea", RUN_PROPS[7].ty),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("rotation", ValueType::Number),
    PropSpec::new("flipH", ValueType::Bool),
    PropSpec::new("flipV", ValueType::Bool),
    PropSpec::new("hidden", ValueType::Bool),
    PropSpec::new("fill", ValueType::Text),
    PropSpec::new("gradient", ValueType::Text),
    PropSpec::new("pattern", ValueType::Text),
    {
        let mut image = PropSpec::new("image", ValueType::Text);
        image.access.get = false;
        image
    },
    PropSpec::new("line", ValueType::Text),
    length("lineWidth", LengthSpec::EXTENT),
    PropSpec::new("geometry", ValueType::Text),
    PropSpec::new("autoFit", ValueType::Token(&super::styles::AUTO_FIT)),
    PropSpec::new("shadow", ValueType::Text),
    length("padding.left", LengthSpec::EXTENT),
    length("padding.top", LengthSpec::EXTENT),
    length("padding.right", LengthSpec::EXTENT),
    length("padding.bottom", LengthSpec::EXTENT),
    PropSpec::new("list", ValueType::Text),
    RUN_PROPS[0],
    RUN_PROPS[1],
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[4],
    RUN_PROPS[5],
    PropSpec::new("lineDash", ValueType::Token(&super::styles::DASH)),
    PropSpec::new("lineJoin", ValueType::Token(&super::styles::JOIN)),
    PropSpec::new("headEnd", ValueType::Token(&super::styles::ARROW)),
    PropSpec::new("tailEnd", ValueType::Token(&super::styles::ARROW)),
    PropSpec::new("miterLimit", ValueType::Number),
    PropSpec::new("lineCap", ValueType::Token(&super::styles::CAP)),
    PropSpec::new("cmpd", ValueType::Token(&super::styles::COMPOUND)),
    PropSpec::new("lineOpacity", ValueType::Number),
    PropSpec::new("valign", ValueType::Text),
    PropSpec::new("wrap", ValueType::Bool),
    PropSpec::new("textDirection", ValueType::Token(&super::styles::FLOW)),
    PropSpec::new("opacity", ValueType::Text),
    PropSpec::new("margin", ValueType::Text),
    PARAGRAPH_FORMAT[0],
    PARAGRAPH_FORMAT[1],
    PARAGRAPH_FORMAT[2],
    PARAGRAPH_FORMAT[3],
    PARAGRAPH_FORMAT[4],
    PARAGRAPH_FORMAT[7],
    PARAGRAPH_FORMAT[8],
    RUN_PROPS[6],
    RUN_PROPS[7],
    RUN_PROPS[11],
    HYPERLINK_PROPS[0],
    HYPERLINK_PROPS[1],
    PropSpec::new("zorder", ValueType::Int),
];

const PLACEHOLDER_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    raw("sourceIndex", ValueType::Int),
    PropSpec::new("placeholderType", ValueType::Text),
    raw("placeholderIndex", ValueType::Int),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("rotation", ValueType::Number),
    PropSpec::new("flipH", ValueType::Bool),
    PropSpec::new("flipV", ValueType::Bool),
    PropSpec::new("hidden", ValueType::Bool),
    PropSpec::new("list", ValueType::Text),
    RUN_PROPS[0],
    RUN_PROPS[1],
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[4],
    RUN_PROPS[5],
    PropSpec::new("fill", ValueType::Text),
    PropSpec::new("line", ValueType::Text),
    length("lineWidth", LengthSpec::EXTENT),
    PropSpec::new("valign", ValueType::Text),
    PropSpec::new("wrap", ValueType::Bool),
    PropSpec::new("textDirection", ValueType::Token(&super::styles::FLOW)),
    PropSpec::new("opacity", ValueType::Text),
    PropSpec::new("margin", ValueType::Text),
    PARAGRAPH_FORMAT[0],
    PARAGRAPH_FORMAT[1],
    PARAGRAPH_FORMAT[2],
    PARAGRAPH_FORMAT[3],
    PARAGRAPH_FORMAT[4],
    PARAGRAPH_FORMAT[7],
    PARAGRAPH_FORMAT[8],
    RUN_PROPS[6],
    RUN_PROPS[7],
    RUN_PROPS[11],
    HYPERLINK_PROPS[0],
    HYPERLINK_PROPS[1],
    PropSpec::new("zorder", ValueType::Int),
];

const PICTURE_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    raw("sourceIndex", ValueType::Int),
    PropSpec::new("frameKind", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("rotation", ValueType::Number),
    PropSpec::new("flipH", ValueType::Bool),
    PropSpec::new("flipV", ValueType::Bool),
    PropSpec::new("hidden", ValueType::Bool),
    PropSpec::new("crop", ValueType::Text),
    PropSpec::new("cropLeft", ValueType::Number),
    PropSpec::new("cropTop", ValueType::Number),
    PropSpec::new("cropRight", ValueType::Number),
    PropSpec::new("cropBottom", ValueType::Number),
    PropSpec::new("brightness", ValueType::Int),
    PropSpec::new("contrast", ValueType::Int),
    PropSpec::new("shadow", ValueType::Text),
    HYPERLINK_PROPS[0],
    HYPERLINK_PROPS[1],
    PropSpec::new("zorder", ValueType::Int),
];

const TABLE_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    raw("sourceIndex", ValueType::Int),
    PropSpec::new("rows", ValueType::Int),
    PropSpec::new("columns", ValueType::Int),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("zorder", ValueType::Int),
];

const GROUP_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    raw("sourceIndex", ValueType::Int),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("rotation", ValueType::Number),
    PropSpec::new("flipH", ValueType::Bool),
    PropSpec::new("flipV", ValueType::Bool),
    PropSpec::new("keepAspect", ValueType::Bool),
    HYPERLINK_PROPS[0],
    HYPERLINK_PROPS[1],
    PropSpec::new("zorder", ValueType::Int),
];

static CONNECTOR_PRESETS: Tokens = Tokens::new(
    "connector preset",
    &["straightConnector1", "bentConnector3", "curvedConnector3"],
    &[
        ("bentconnector2", 1),
        ("curve", 2),
        ("curved", 2),
        ("curvedconnector2", 2),
        ("elbow", 1),
        ("straight", 0),
    ],
);

const CONNECTOR_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("shape", ValueType::Token(&CONNECTOR_PRESETS)),
    PropSpec::new("startShape", ValueType::Int),
    PropSpec::new("startIdx", ValueType::Int),
    PropSpec::new("endShape", ValueType::Int),
    PropSpec::new("endIdx", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    raw("sourceIndex", ValueType::Int),
    PropSpec::new("shapeType", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("length", ValueType::Number),
    PropSpec::new("color", ValueType::Text),
    length("lineWidth", LengthSpec::EXTENT),
    PropSpec::new("lineDash", ValueType::Token(&super::styles::DASH)),
    PropSpec::new("lineJoin", ValueType::Token(&super::styles::JOIN)),
    PropSpec::new("headEnd", ValueType::Token(&super::styles::ARROW)),
    PropSpec::new("tailEnd", ValueType::Token(&super::styles::ARROW)),
    PropSpec::new("miterLimit", ValueType::Number),
    PropSpec::new("rotation", ValueType::Number),
    PropSpec::new("flipH", ValueType::Bool),
    PropSpec::new("flipV", ValueType::Bool),
    PropSpec::new("zorder", ValueType::Int),
];

const TREE: &[Kind] = &[
    Kind::Shape,
    Kind::Placeholder,
    Kind::Picture,
    Kind::Table,
    Kind::Chart,
    Kind::Group,
    Kind::Connector,
    Kind::SmartArt,
    Kind::Ole,
    Kind::Video,
    Kind::Audio,
    Kind::Media,
];

const TREE_PARENTS: &[Kind] = &[
    Kind::Slide,
    Kind::Group,
    Kind::SlideMaster,
    Kind::SlideLayout,
];

const SHAPE_IDS: &[&str] = &["id", "name"];

/// Speaker notes: the text of the notes page's body placeholder.
const NOTES_PROPS: &[PropSpec] = &[PropSpec::new("text", ValueType::Text)];

/// A slide comment (`Comment10Container`), in the PPTX comment
/// vocabulary: the anchor is in master units, read as a length.
pub(crate) const COMMENT_PROPS: &[PropSpec] = &[
    PropSpec::new("text", ValueType::Text),
    PropSpec::new("author", ValueType::Text),
    PropSpec::new("initials", ValueType::Text),
    PropSpec::new("index", ValueType::Int),
    PropSpec::new("date", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
];

/// Run underline: the binary format's `CFStyle` underline is
/// single or none, printed as the PPTX `underline` tokens.
pub(crate) static UNDERLINE: Tokens = Tokens::new("underline", &["single", "none"], &[("sng", 0)]);

/// A text run: one `StyleTextPropAtom` character run's piece
/// of a paragraph, in the PPTX run vocabulary. `font.latin` is the
/// `FontCollection` typeface; `color` reads an sRGB color only.
pub(crate) const RUN_PROPS: &[PropSpec] = &[
    PropSpec::new("font.latin", ValueType::Text),
    PropSpec::new("size", ValueType::Length(LengthSpec::FONT_SIZE)),
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("underline", ValueType::Token(&UNDERLINE)),
    PropSpec::new("color", ValueType::Color(ColorContext::Drawing)),
    PropSpec::new("font", ValueType::Text),
    PropSpec::new("font.ea", ValueType::Text),
    PropSpec::new("baseline", ValueType::Text),
    PropSpec::new("superscript", ValueType::Bool),
    PropSpec::new("subscript", ValueType::Bool),
    PropSpec::new("lang", ValueType::Text),
    HYPERLINK_PROPS[0],
    HYPERLINK_PROPS[1],
];

/// An OLE object frame: a picture frame showing an embedded or
/// linked object, with the object's `ProgID`.
const OLE_PROPS: &[PropSpec] = &[
    raw("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    PropSpec::new("linked", ValueType::Bool),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("zorder", ValueType::Int),
];

/// An equation: an Equation Editor 3.0 (`Equation.3`) or MathType
/// (`Equation.DSMT4`) OLE object shown in a picture frame. `latex` is its
/// MTEF converted to LaTeX (absent without the `equation` feature or when
/// the MTEF does not convert), `mtef` its `Equation Native` stream as
/// stored (base64), `progId` the object's ProgID, the frame's shape id and
/// anchor, and `error`, why the object's storage cannot be read (when it
/// cannot; `latex` and `mtef` are then absent).
pub(crate) const EQUATION_PROPS: &[PropSpec] = &[
    raw("id", ValueType::Int),
    PropSpec::new("latex", ValueType::Text),
    PropSpec::new("mtef", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("error", ValueType::Text),
];

/// These aliases use the same slot order as the presentation theme properties.
pub(super) static THEME_PROPS: &[PropSpec] = &[
    scheme_color("dk1", 0).readable(),
    scheme_color("lt1", 1).readable(),
    scheme_color("dk2", 2).readable(),
    scheme_color("lt2", 3).readable(),
    scheme_color("accent1", 4).readable(),
    scheme_color("accent2", 5).readable(),
    scheme_color("accent3", 6).readable(),
    scheme_color("accent4", 7).readable(),
    scheme_color("accent5", 8).readable(),
    scheme_color("accent6", 9).readable(),
    scheme_color("hyperlink", 10).readable(),
    scheme_color("followedhyperlink", 11).readable(),
    PropSpec::new("headingFont", ValueType::Text),
    PropSpec::new("bodyFont", ValueType::Text),
    PropSpec::new("headingFont.ea", ValueType::Text),
    PropSpec::new("bodyFont.ea", ValueType::Text),
    PropSpec::new("headingFont.cs", ValueType::Text),
    PropSpec::new("bodyFont.cs", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
];

/// A click hyperlink, in the PPTX vocabulary: `link` is a URL,
/// `slide[N]`, or `firstslide`, `lastslide`, `nextslide`, `previousslide`,
/// `endshow`; `tooltip` is the screen tip.
pub(crate) const HYPERLINK_PROPS: &[PropSpec] = &[
    PropSpec::new("link", ValueType::Text),
    PropSpec::new("tooltip", ValueType::Text),
];

/// A table row: a band of the table group's cell shapes; its
/// height is the distance to the next row's top.
const ROW_PROPS: &[PropSpec] = &[
    length("height", LengthSpec::EXTENT),
    PropSpec::new("c1", ValueType::Text),
    PropSpec::new("c2", ValueType::Text),
    PropSpec::new("c3", ValueType::Text),
    PropSpec::new("c4", ValueType::Text),
    PropSpec::new("c5", ValueType::Text),
    PropSpec::new("c6", ValueType::Text),
    PropSpec::new("c7", ValueType::Text),
    PropSpec::new("c8", ValueType::Text),
    PropSpec::new("c9", ValueType::Text),
    PropSpec::new("c10", ValueType::Text),
    PropSpec::new("c11", ValueType::Text),
    PropSpec::new("c12", ValueType::Text),
    PropSpec::new("c13", ValueType::Text),
    PropSpec::new("c14", ValueType::Text),
    PropSpec::new("c15", ValueType::Text),
    PropSpec::new("c16", ValueType::Text),
    PropSpec::new("c17", ValueType::Text),
    PropSpec::new("c18", ValueType::Text),
    PropSpec::new("c19", ValueType::Text),
    PropSpec::new("c20", ValueType::Text),
];

const fn add_only(mut spec: PropSpec) -> crate::registry::Entry<usize> {
    spec.access.get = false;
    let mut entry = crate::registry::Entry::read(spec);
    entry.access = crate::registry::Access::Add(0);
    entry
}

const fn row_entries() -> [crate::registry::Entry<usize>; ROW_PROPS.len() + 1] {
    let mut entries = [add_only(PropSpec::new("cols", ValueType::Int)); ROW_PROPS.len() + 1];
    entries[0] = crate::registry::Entry::read(ROW_PROPS[0]);
    entries[0].access = crate::registry::Access::SetAndAdd(0);
    let mut index = 1;
    while index < ROW_PROPS.len() {
        entries[index] = crate::registry::Entry::read(ROW_PROPS[index]);
        entries[index].access = crate::registry::Access::SetAndAdd(index - 1);
        index += 1;
    }
    entries
}
pub(super) const ROW_WRITE_TABLE: crate::registry::Table<usize, { ROW_PROPS.len() + 1 }, 0> =
    crate::registry::Table::new(row_entries(), []);

pub(super) const COLUMN_WRITE_TABLE: crate::registry::Table<usize, 2, 0> = {
    let mut width = crate::registry::Entry::read(COLUMN_PROPS[0]);
    width.access = crate::registry::Access::SetAndAdd(0);
    crate::registry::Table::new(
        [width, add_only(PropSpec::new("text", ValueType::Text))],
        [],
    )
};

/// A table cell: one cell shape; its text is the node's text
/// member and `text` a write-only registry key, as for paragraphs.
const CELL_PROPS: &[PropSpec] = &[
    PropSpec::new("colspan", ValueType::Int),
    PropSpec::new("rowspan", ValueType::Int),
    PropSpec::new("fill", ValueType::Text),
    PropSpec::new("opacity", ValueType::Text),
    PropSpec::new("valign", ValueType::Token(&super::styles::VERTICAL)),
    PropSpec::new("textDirection", ValueType::Token(&super::styles::FLOW)),
    PropSpec::new("wrap", ValueType::Bool),
    length("padding", LengthSpec::EXTENT),
    length("padding.left", LengthSpec::EXTENT),
    length("padding.top", LengthSpec::EXTENT),
    length("padding.right", LengthSpec::EXTENT),
    length("padding.bottom", LengthSpec::EXTENT),
    PARAGRAPH_FORMAT[0],
    PARAGRAPH_FORMAT[1],
    PARAGRAPH_FORMAT[2],
    PARAGRAPH_FORMAT[3],
    PARAGRAPH_FORMAT[4],
    RUN_PROPS[1],
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[4],
    RUN_PROPS[5],
    RUN_PROPS[6],
    RUN_PROPS[8],
];

/// A table column: its width.
const COLUMN_PROPS: &[PropSpec] = &[length("width", LengthSpec::EXTENT)];

static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);
const PARAGRAPH_FORMAT: &[PropSpec] = &[
    PropSpec::new(
        "align",
        ValueType::Token(&super::super::presentation_values::ALIGN),
    ),
    PropSpec::new("direction", ValueType::Token(&DIRECTION)),
    PropSpec::new("lineSpacing", ValueType::Text),
    PropSpec::new("spaceBefore", ValueType::Text),
    PropSpec::new("spaceAfter", ValueType::Text),
    PropSpec::new("list", ValueType::Text),
    PropSpec::new("level", ValueType::Int),
    length("indent", LengthSpec::POSITION),
    length("marginLeft", LengthSpec::POSITION),
    PropSpec::new("tabs", ValueType::List),
];

const fn paragraph_entries() -> [crate::registry::Entry<()>; PARAGRAPH_FORMAT.len()] {
    let mut entries = [crate::registry::Entry::read(PARAGRAPH_FORMAT[0]); PARAGRAPH_FORMAT.len()];
    let mut i = 0;
    while i < entries.len() {
        entries[i] = crate::registry::Entry::read(PARAGRAPH_FORMAT[i]);
        entries[i].access = crate::registry::Access::Set(());
        entries[i].clear = same_name(PARAGRAPH_FORMAT[i].name, "tabs");
        if same_name(PARAGRAPH_FORMAT[i].name, "level") {
            entries[i].constraint = crate::registry::Constraint::Int { min: 0, max: 4 };
        } else if same_name(PARAGRAPH_FORMAT[i].name, "marginLeft")
            || same_name(PARAGRAPH_FORMAT[i].name, "indent")
        {
            use crate::value::Length;
            let extent = i16::MAX as i64 * 914_400 / 576;
            entries[i].constraint = crate::registry::Constraint::Length {
                min: Length::from_emu(if same_name(PARAGRAPH_FORMAT[i].name, "indent") {
                    -extent
                } else {
                    0
                }),
                max: Length::from_emu(extent),
            };
        }

        i += 1;
    }
    entries
}
pub(super) const PARAGRAPH_FORMAT_TABLE: crate::registry::Table<(), { PARAGRAPH_FORMAT.len() }, 0> =
    crate::registry::Table::new(paragraph_entries(), []);

/// A paragraph of a shape's text body: the text between paragraph marks. Its
/// text is the node's text member, as for PPTX paragraphs; `text` is a
/// write-only registry key.
const PARAGRAPH_PROPS: &[PropSpec] = &[
    PropSpec::new("list", ValueType::Text),
    PropSpec::new(
        "align",
        ValueType::Token(&super::super::presentation_values::ALIGN),
    ),
    length("indent", LengthSpec::POSITION),
    length("marginLeft", LengthSpec::POSITION),
    PARAGRAPH_FORMAT[9],
    PropSpec::new("level", ValueType::Int),
    RUN_PROPS[0],
    RUN_PROPS[1],
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[4],
    RUN_PROPS[5],
    PARAGRAPH_FORMAT[1],
    PARAGRAPH_FORMAT[2],
    PARAGRAPH_FORMAT[3],
    PARAGRAPH_FORMAT[4],
    RUN_PROPS[6],
    RUN_PROPS[7],
    RUN_PROPS[11],
];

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

static SMARTART_GAP: GapSpec = element_gap(
    "smartart",
    "PPT SmartArt and diagram groups",
    "a legacy PPT file keeps SmartArt and PowerPoint 97 diagrams as drawn OfficeArt groups, which read as group and shape nodes; no semantic diagram model is projected",
);
static ZOOM_GAP: GapSpec = element_gap(
    "zoom",
    "wontfix: PPTX-only",
    "slide and section zoom are PowerPoint 2016 OOXML objects; the legacy binary format has no zoom record",
);
static MODEL3D_GAP: GapSpec = element_gap(
    "model3d",
    "wontfix: PPTX-only",
    "3D models are PowerPoint 2019 OOXML objects; the legacy binary format has no 3D-model record",
);
const fn master_property(name: &'static str, ty: ValueType) -> PropSpec {
    let mut entry = PropSpec::new(name, ty);
    entry.access.set = true;
    entry.admission.clear = same_name(name, "background");
    entry
}
static MASTER_PROPS: &[PropSpec] = &[
    master_property("background", ValueType::Text),
    master_property("background.alpha", ValueType::Int),
    master_property("background.mode", ValueType::Text),
    PropSpec::new("masterId", ValueType::Int),
    PropSpec::new("masterType", ValueType::Text),
    PropSpec::new("parentMasterId", ValueType::Int),
    master_property("name", ValueType::Text),
    PropSpec::new("persistId", ValueType::Int),
    PropSpec::new("titleSizePt", ValueType::Int),
    PropSpec::new("bodySizePt", ValueType::Int),
];
static LAYOUT_GAP: GapSpec = element_gap(
    "slideLayout",
    "PPT layouts as nodes",
    "a legacy PPT slide names a layout type in its slide atom (PowerPoint 2007 and later add one master per layout); there are no layout records to expose as navigable nodes yet",
);
static MODERN_COMMENT_GAP: GapSpec = element_gap(
    "modernComment",
    "wontfix: PPTX-only",
    "modern threaded comments are a PowerPoint 2019 OOXML part; legacy PPT comments are Comment10Container records, read and written as comment elements",
);
static REPLY_GAP: GapSpec = element_gap(
    "reply",
    "wontfix: PPTX-only",
    "threaded-comment replies are a PowerPoint 2019 OOXML part; legacy PPT comments have no replies",
);
const ANIMATION_PROPS: &[PropSpec] = &[
    PropSpec::new("recordKind", ValueType::Text),
    PropSpec::new("shapeId", ValueType::Int),
    PropSpec::new("class", ValueType::Text),
    PropSpec::new("effect", ValueType::Text),
    PropSpec::new("presetId", ValueType::Int),
    PropSpec::new("trigger", ValueType::Text),
    PropSpec::new("order", ValueType::Int),
    PropSpec::new("delay", ValueType::Int),
    PropSpec::new("buildId", ValueType::Int),
];
static AXIS_GAP: GapSpec = element_gap(
    "axis",
    "PPT chart series and axes",
    "the MS-OGRAPH chart model reads axes, but the unified layer does not expose individual axis nodes",
);
static NOTE_SLIDE_GAP: GapSpec = element_gap(
    "noteSlide",
    "not supported yet",
    "legacy PPT notes slides are not exposed as navigable nodes",
);
const NOTES_MASTER_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("persistId", ValueType::Int),
];

static PICTURE_MEDIA_GAP: GapSpec = property_gap(
    "picture",
    "mediaType",
    "not supported yet",
    "legacy PPT frame classification is exposed as frameKind",
);
static STATS_CHART_GAP: GapSpec = GapSpec {
    subject: Subject::ViewWire("stats.charts"),
    code: Code::UnsupportedCapability,
    follow_up: "not supported yet",
    reason: "legacy PPT has no chart-part model from which the stats view can count charts",
};

/// The complete shared presentation vocabulary with native PPT read support
/// for the presentation, slide and shape-tree projections.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: Kind::Presentation,
    elements: &[
        element(
            Kind::Presentation,
            "presentation",
            &["presentation"],
            &[],
            &[
                Kind::Slide,
                Kind::SlideMaster,
                Kind::Theme,
                Kind::NotesMaster,
            ],
            &[],
            &["/"],
            PRESENTATION_PROPS,
        ),
        element(
            Kind::Slide,
            "slide",
            &["slide"],
            &[Kind::Presentation],
            &[
                Kind::Shape,
                Kind::Placeholder,
                Kind::Picture,
                Kind::Table,
                Kind::Chart,
                Kind::Group,
                Kind::Connector,
                Kind::SmartArt,
                Kind::Ole,
                Kind::Video,
                Kind::Audio,
                Kind::Media,
                Kind::Notes,
                Kind::Comment,
                Kind::Equation,
                Kind::Zoom,
                Kind::Model3d,
                Kind::ModernComment,
                Kind::NoteSlide,
                Kind::Animation,
            ],
            &[],
            &["/slide[N]"],
            SLIDE_PROPS,
        ),
        element(
            Kind::Shape,
            "shape",
            &["shape", "textbox", "title"],
            TREE_PARENTS,
            &[Kind::Paragraph, Kind::Hyperlink],
            SHAPE_IDS,
            &["/slide[N]/shape[N]"],
            SHAPE_PROPS,
        ),
        element(
            Kind::Placeholder,
            "placeholder",
            &["ph", "placeholder"],
            TREE_PARENTS,
            &[Kind::Paragraph],
            &["type", "idx", "id", "name"],
            &["/slide[N]/placeholder[N]", "/slide[N]/placeholder[TYPE]"],
            PLACEHOLDER_PROPS,
        ),
        element(
            Kind::Picture,
            "picture",
            &["image", "img", "pic", "picture"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/picture[N]"],
            PICTURE_PROPS,
        ),
        element(
            Kind::Table,
            "table",
            &["table"],
            TREE_PARENTS,
            &[Kind::Row, Kind::Col],
            SHAPE_IDS,
            &["/slide[N]/table[N]"],
            TABLE_PROPS,
        ),
        element(
            Kind::Row,
            "tr",
            &["row", "tr"],
            &[Kind::Table],
            &[Kind::Cell],
            &[],
            &["/slide[N]/table[N]/tr[N]"],
            ROW_PROPS,
        ),
        element(
            Kind::Cell,
            "tc",
            &["cell", "tc"],
            &[Kind::Row],
            &[Kind::Paragraph],
            &[],
            &["/slide[N]/table[N]/tr[N]/tc[N]"],
            CELL_PROPS,
        ),
        element(
            Kind::Chart,
            "chart",
            &["chart"],
            TREE_PARENTS,
            &[Kind::Series, Kind::Axis],
            &[],
            &["/slide[N]/chart[N]"],
            CHART_PROPS,
        ),
        element(
            Kind::Group,
            "group",
            &["group"],
            TREE_PARENTS,
            TREE,
            SHAPE_IDS,
            &["/slide[N]/group[N]"],
            GROUP_PROPS,
        ),
        element(
            Kind::Connector,
            "connector",
            &["connection", "connector"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/connector[N]"],
            CONNECTOR_PROPS,
        ),
        gap(
            Kind::SmartArt,
            "smartart",
            &["smartart"],
            TREE_PARENTS,
            &[],
            &["/slide[N]/smartart[N]"],
            &SMARTART_GAP,
        ),
        element(
            Kind::Ole,
            "ole",
            &["embed", "object", "ole", "oleobject"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/ole[N]"],
            OLE_PROPS,
        ),
        element(
            Kind::Paragraph,
            "paragraph",
            &["p", "paragraph"],
            &[Kind::Shape, Kind::Placeholder, Kind::Cell],
            &[Kind::Run, Kind::LineBreak],
            &[],
            &[
                "/slide[N]/shape[N]/paragraph[N]",
                "/slide[N]/table[N]/tr[N]/tc[N]/paragraph[N]",
                "/slide[N]/group[N]/table[N]/tr[N]/tc[N]/paragraph[N]",
            ],
            PARAGRAPH_PROPS,
        ),
        element(
            Kind::Run,
            "run",
            &["r", "run"],
            &[Kind::Paragraph],
            &[Kind::Hyperlink],
            &[],
            &[
                "/slide[N]/shape[N]/paragraph[N]/run[N]",
                "/slide[N]/table[N]/tr[N]/tc[N]/paragraph[N]/run[N]",
                "/slide[N]/group[N]/table[N]/tr[N]/tc[N]/paragraph[N]/run[N]",
            ],
            RUN_PROPS,
        ),
        element(
            Kind::LineBreak,
            "linebreak",
            &["br", "linebreak"],
            &[Kind::Paragraph],
            &[],
            &[],
            &["/slide[N]/shape[N]/paragraph[N]/linebreak[N]"],
            &[],
        ),
        element(
            Kind::Notes,
            "notes",
            &["notes"],
            &[Kind::Slide],
            &[],
            &[],
            &["/slide[N]/notes"],
            NOTES_PROPS,
        ),
        element(
            Kind::Comment,
            "comment",
            &["comment"],
            &[Kind::Slide],
            &[],
            &[],
            &["/slide[N]/comment[N]"],
            COMMENT_PROPS,
        ),
        element(
            Kind::Video,
            "video",
            &["video"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/video[N]"],
            MEDIA_PROPS,
        ),
        element(
            Kind::Audio,
            "audio",
            &["audio"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/audio[N]"],
            MEDIA_PROPS,
        ),
        element(
            Kind::Media,
            "media",
            &["media"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/media[N]"],
            MEDIA_PROPS,
        ),
        element(
            Kind::Equation,
            "equation",
            &["equation", "math"],
            &[Kind::Slide],
            &[],
            &[],
            &["/slide[N]/equation[N]"],
            EQUATION_PROPS,
        ),
        gap(
            Kind::Zoom,
            "zoom",
            &["slidezoom", "zoom"],
            &[Kind::Slide],
            &[],
            &["/slide[N]/zoom[N]"],
            &ZOOM_GAP,
        ),
        gap(
            Kind::Model3d,
            "model3d",
            &["3dmodel", "model3d"],
            &[Kind::Slide],
            &[],
            &["/slide[N]/model3d[N]"],
            &MODEL3D_GAP,
        ),
        element(
            Kind::SlideMaster,
            "slideMaster",
            &["slidemaster"],
            &[Kind::Presentation],
            &[],
            &[],
            &["/slideMaster[N]"],
            MASTER_PROPS,
        ),
        gap(
            Kind::SlideLayout,
            "slideLayout",
            &["layout", "slidelayout"],
            &[Kind::SlideMaster],
            TREE,
            &["/slidemaster[N]/slidelayout[N]", "/slidelayout[N]"],
            &LAYOUT_GAP,
        ),
        element(
            Kind::Theme,
            "theme",
            &["theme"],
            &[Kind::Presentation],
            &[],
            &[],
            &["/theme"],
            THEME_PROPS,
        ),
        gap(
            Kind::ModernComment,
            "modernComment",
            &[
                "modern-comment",
                "moderncomment",
                "thread",
                "threadedcomment",
            ],
            &[Kind::Slide],
            &[Kind::Reply],
            &["/slide[N]/moderncomment[N]"],
            &MODERN_COMMENT_GAP,
        ),
        gap(
            Kind::Reply,
            "reply",
            &["reply"],
            &[Kind::ModernComment],
            &[],
            &["/slide[N]/moderncomment[N]/reply[N]"],
            &REPLY_GAP,
        ),
        element(
            Kind::Hyperlink,
            "hyperlink",
            &["hlink", "hyperlink"],
            &[Kind::Shape, Kind::Run],
            &[],
            &[],
            &[
                "/slide[N]/shape[N]/hyperlink",
                "/slide[N]/shape[N]/paragraph[N]/run[N]/hyperlink",
            ],
            HYPERLINK_PROPS,
        ),
        element(
            Kind::Animation,
            "animation",
            &["animate", "animation"],
            &[Kind::Slide],
            &[],
            &[],
            &["/slide[N]/animation[N]"],
            ANIMATION_PROPS,
        ),
        element(
            Kind::Series,
            "series",
            &["series"],
            &[Kind::Chart],
            &[],
            &[],
            &["/slide[N]/chart[N]/series[N]"],
            SERIES_PROPS,
        ),
        gap(
            Kind::Axis,
            "axis",
            &["axis"],
            &[Kind::Chart],
            &[],
            &["/slide[N]/chart[N]/axis[@role=ROLE]"],
            &AXIS_GAP,
        ),
        element(
            Kind::Col,
            "col",
            &["col", "column"],
            &[Kind::Table],
            &[],
            &[],
            &["/slide[N]/table[N]/col[N]"],
            COLUMN_PROPS,
        ),
        gap(
            Kind::NoteSlide,
            "noteSlide",
            &["noteslide"],
            &[Kind::Slide],
            &[],
            &["/slide[N]/noteSlide"],
            &NOTE_SLIDE_GAP,
        ),
        element(
            Kind::NotesMaster,
            "notesMaster",
            &["notesmaster"],
            &[Kind::Presentation],
            &[],
            &[],
            &["/notesMaster"],
            NOTES_MASTER_PROPS,
        ),
    ],
    gaps: &[
        PICTURE_MEDIA_GAP,
        STATS_CHART_GAP,
        // OfficeCLI's Mermaid `diagram`.
        GapSpec {
            subject: Subject::ElementWire("diagram"),
            code: Code::UnsupportedPath,
            follow_up: "none: out of scope",
            reason: "OfficeCLI's diagram renders Mermaid text into shapes or a picture; rendering is outside the unified API, and SmartArt is the smartart element",
        },
    ],
};

check_format_spec!(SPEC);

const _: () = assert!(SPEC.elements.len() <= 128);

/// Setter keys shared by the PPT shape and placeholder registries.
#[derive(Clone, Copy)]
pub(super) enum ShapeSetter {
    Order,
    Source,
    Graph(crate::format::biff_chart::ChartKey),
    Drawing,
    Border(litchi_ppt::slide_order::TableEdge),
    Text,
    FlipH,
    FlipV,
    X,
    Y,
    Width,
    Height,
}

/// Setter key for the fixed-width slide visibility owner.
#[derive(Clone, Copy)]
pub(super) enum SlideSetter {
    Body,
    Name,
    Title,
    Background,
    DuplicateFrom,
    Layout,
    MasterId,
    Speed,
    Notes,
    Hidden,
    AdvanceTime,
    AdvanceClick,
    Transition,
}

const fn drawing_key(name: &str) -> bool {
    let names = [
        "name",
        "alt",
        "fill",
        "gradient",
        "pattern",
        "image",
        "line",
        "lineWidth",
        "geometry",
        "hidden",
        "rotation",
        "crop",
        "cropLeft",
        "cropRight",
        "cropTop",
        "cropBottom",
        "brightness",
        "contrast",
        "keepAspect",
        "autoFit",
        "shadow",
        "padding.left",
        "padding.top",
        "padding.right",
        "padding.bottom",
        "margin",
        "lineCap",
        "cmpd",
        "lineOpacity",
        "lineDash",
        "lineJoin",
        "headEnd",
        "tailEnd",
        "miterLimit",
        "valign",
        "wrap",
        "textDirection",
        "opacity",
    ];
    let mut i = 0;
    while i < names.len() {
        if same_name(name, names[i]) {
            return true;
        }
        i += 1;
    }
    false
}

const fn drawing_constraint(name: &str) -> crate::registry::Constraint {
    use crate::registry::Constraint;
    use crate::value::Length;
    if same_name(name, "rotation") {
        Constraint::Number {
            min: -360.0,
            max: 360.0,
        }
    } else if same_name(name, "brightness") || same_name(name, "contrast") {
        Constraint::Int {
            min: -100,
            max: 100,
        }
    } else if same_name(name, "lineOpacity") {
        Constraint::Number {
            min: 0.0,
            max: 100.0,
        }
    } else if same_name(name, "miterLimit") {
        Constraint::Number {
            min: 1.0,
            max: i32::MAX as f64 / 65536.0,
        }
    } else if same_name(name, "cropLeft")
        || same_name(name, "cropRight")
        || same_name(name, "cropTop")
        || same_name(name, "cropBottom")
    {
        Constraint::Number {
            min: -100.0,
            max: 65535.0 * 100.0 / 65536.0,
        }
    } else if same_name(name, "lineWidth") {
        Constraint::Length {
            min: Length::from_emu(0),
            max: Length::from_emu(20_116_800),
        }
    } else if same_name(name, "padding")
        || same_name(name, "padding.left")
        || same_name(name, "padding.right")
        || same_name(name, "padding.top")
        || same_name(name, "padding.bottom")
    {
        Constraint::Length {
            min: Length::from_emu(0),
            max: Length::from_emu(51_206_400),
        }
    } else {
        Constraint::None
    }
}

const fn shape_write_entries<const N: usize>(
    readable: &[PropSpec],
    kind: Kind,
) -> [crate::registry::Entry<ShapeSetter>; N] {
    use crate::registry::{Access as WriteAccess, Constraint, Entry};

    let mut text_spec = PropSpec::new("text", ValueType::Text);
    text_spec.access.get = false;
    let text = Entry {
        spec: text_spec,
        access: WriteAccess::Set(ShapeSetter::Text),
        constraint: Constraint::None,
        clear: true,
    };
    let mut entries = [text; N];
    let mut index = 0;
    while index < readable.len() {
        entries[index] = Entry::read(readable[index]);
        let setter = if same_name(readable[index].name, "zorder") {
            Some(ShapeSetter::Order)
        } else if drawing_key(readable[index].name)
            || matches!(kind, Kind::Connector) && same_name(readable[index].name, "color")
        {
            Some(ShapeSetter::Drawing)
        } else if same_name(readable[index].name, "flipH") {
            if matches!(kind, Kind::Placeholder) {
                None
            } else {
                Some(ShapeSetter::FlipH)
            }
        } else if same_name(readable[index].name, "flipV") {
            Some(ShapeSetter::FlipV)
        } else if same_name(readable[index].name, "x") {
            Some(ShapeSetter::X)
        } else if same_name(readable[index].name, "y") {
            Some(ShapeSetter::Y)
        } else if same_name(readable[index].name, "width") {
            Some(ShapeSetter::Width)
        } else if same_name(readable[index].name, "height") {
            Some(ShapeSetter::Height)
        } else {
            None
        };
        if let Some(setter) = setter {
            entries[index].access = if matches!(kind, Kind::Connector | Kind::Picture) {
                WriteAccess::SetAndAdd(setter)
            } else {
                WriteAccess::Set(setter)
            };
            entries[index].constraint = drawing_constraint(readable[index].name);
            if matches!(setter, ShapeSetter::Order) {
                entries[index].constraint = Constraint::Int {
                    min: 1,
                    max: u32::MAX as i64,
                };
            } else if matches!(setter, ShapeSetter::Width | ShapeSetter::Height) {
                entries[index].constraint = Constraint::Length {
                    min: crate::value::Length::from_emu(0),
                    max: crate::value::Length::from_emu(i64::MAX),
                };
            }
        } else if matches!(kind, Kind::Connector) && same_name(readable[index].name, "shape") {
            entries[index].access = WriteAccess::SetAndAdd(ShapeSetter::Drawing);
        }
        index += 1;
    }
    if N > readable.len() {
        entries[N - 1] = text;
    }
    entries
}

/// Frame edits use the same native ClientAnchor transaction as ordinary shapes.
macro_rules! frame_tables {
    ($($table:ident: $props:ident => $kind:ident),+ $(,)?) => {$(
        pub(super) const $table: crate::registry::Table<ShapeSetter, { $props.len() }, 0> =
            crate::registry::Table::new(shape_write_entries($props, Kind::$kind), []);
    )+};
}
frame_tables! {
    GROUP_FRAME: GROUP_PROPS => Group,
}

pub(super) fn is_link_key(name: &str) -> bool {
    HYPERLINK_PROPS
        .iter()
        .any(|p| p.name.eq_ignore_ascii_case(name))
}

const fn link_capabilities<const N: usize>(mut properties: [PropSpec; N]) -> [PropSpec; N] {
    let links = HYPERLINK_WRITE_TABLE.readable();
    let mut i = 0;
    while i < N {
        let mut j = 0;
        while j < links.len() {
            if same_name(properties[i].name, links[j].name) {
                let mut entry = crate::registry::Entry::read(properties[i]);
                entry.access = crate::registry::Access::Set(());
                entry.clear = true;
                properties[i] = crate::registry::Table::<(), 1, 0>::new([entry], []).readable()[0];
            }
            j += 1;
        }
        i += 1;
    }
    properties
}
pub(super) static GROUP_CAPABILITY_PROPS: &[PropSpec] = &{
    let base = GROUP_FRAME.readable();
    let mut props = [PropSpec::new("shapes", ValueType::List); GROUP_PROPS.len() + 2];
    let mut i = 0;
    while i < base.len() {
        props[i] = base[i];
        if same_name(base[i].name, "name") {
            props[i].access.add = true;
        }
        i += 1;
    }
    props[i].access.get = false;
    props[i].access.add = true;
    props[i + 1] = PropSpec::new("ungroup", ValueType::Bool);
    props[i + 1].access.get = false;
    props[i + 1].access.set = true;
    props
};

pub(super) fn is_character_key(key: &str) -> bool {
    RUN_PROPS[..RUN_PROPS.len() - 2]
        .iter()
        .chain(PARAGRAPH_FORMAT)
        .any(|spec| spec.name.eq_ignore_ascii_case(key))
}

const fn body_capabilities<const N: usize>(mut properties: [PropSpec; N]) -> [PropSpec; N] {
    let run = RUN_WRITE_TABLE.readable();
    let mut i = 0;
    while i < N {
        let mut j = 0;
        while j < RUN_PROPS.len() {
            if same_name(properties[i].name, run[j].name) {
                properties[i] = run[j];
                properties[i].access.add = false;
            }
            j += 1;
        }
        let pf = PARAGRAPH_FORMAT_TABLE.readable();
        let mut j = 0;
        while j < pf.len() {
            if same_name(properties[i].name, pf[j].name) {
                properties[i] = pf[j];
            }
            j += 1;
        }
        i += 1;
    }
    link_capabilities(properties)
}

const fn same_name(left: &str, right: &str) -> bool {
    let left = left.as_bytes();
    let right = right.as_bytes();
    if left.len() != right.len() {
        return false;
    }
    let mut index = 0;
    while index < left.len() {
        if !left[index].eq_ignore_ascii_case(&right[index]) {
            return false;
        }
        index += 1;
    }
    true
}

const SHAPE_WRITE_COUNT: usize = SHAPE_PROPS.len() + 1;
const PLACEHOLDER_WRITE_COUNT: usize = PLACEHOLDER_PROPS.len() + 1;

pub(super) static SHAPE_WRITE_TABLE: crate::registry::Table<ShapeSetter, SHAPE_WRITE_COUNT, 0> =
    crate::registry::Table::new(
        shape_write_entries::<SHAPE_WRITE_COUNT>(SHAPE_PROPS, Kind::Shape),
        [],
    );
pub(crate) static SHAPE_CAPABILITY_PROPS: &[PropSpec] = &{
    let mut props = body_capabilities(SHAPE_WRITE_TABLE.readable());
    let mut i = 0;
    while i < props.len() {
        let name = props[i].name;
        props[i].access.add =
            props[i].access.set && !same_name(name, "indent") && !same_name(name, "marginLeft");
        i += 1;
    }
    props
};

pub(super) const PLACEHOLDER_WRITE_TABLE: crate::registry::Table<
    ShapeSetter,
    PLACEHOLDER_WRITE_COUNT,
    0,
> = crate::registry::Table::new(
    shape_write_entries::<PLACEHOLDER_WRITE_COUNT>(PLACEHOLDER_PROPS, Kind::Placeholder),
    [],
);
pub(crate) const PLACEHOLDER_CAPABILITY_PROPS: &[PropSpec] =
    &body_capabilities(PLACEHOLDER_WRITE_TABLE.readable());

pub(super) static PICTURE_WRITE_TABLE: crate::registry::Table<
    ShapeSetter,
    { PICTURE_PROPS.len() + 1 },
    1,
> = {
    let mut entries = shape_write_entries(PICTURE_PROPS, Kind::Picture);
    let mut src = PropSpec::new("src", ValueType::Text);
    src.access.get = false;
    entries[PICTURE_PROPS.len()] = crate::registry::Entry {
        spec: src,
        access: crate::registry::Access::SetAndAdd(ShapeSetter::Source),
        constraint: crate::registry::Constraint::NotEmpty,
        clear: false,
    };
    crate::registry::Table::new(
        entries,
        [crate::registry::Alias {
            name: "path",
            entry: PICTURE_PROPS.len(),
        }],
    )
};
pub(crate) const PICTURE_CAPABILITY_PROPS: &[PropSpec] =
    &link_capabilities(PICTURE_WRITE_TABLE.readable());

const SLIDE_WRITE_COUNT: usize = SLIDE_PROPS.len() + 2;
const fn slide_write_entries() -> [crate::registry::Entry<SlideSetter>; SLIDE_WRITE_COUNT] {
    use crate::registry::{Access as WriteAccess, Entry};

    let mut entries = [Entry::read(SLIDE_PROPS[0]); SLIDE_WRITE_COUNT];
    let mut index = 0;
    while index < SLIDE_PROPS.len() {
        entries[index] = Entry::read(SLIDE_PROPS[index]);
        if same_name(SLIDE_PROPS[index].name, "name") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::Name);
        } else if same_name(SLIDE_PROPS[index].name, "hidden") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::Hidden);
        } else if same_name(SLIDE_PROPS[index].name, "title") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::Title);
        } else if same_name(SLIDE_PROPS[index].name, "background")
            || same_name(SLIDE_PROPS[index].name, "background.alpha")
            || same_name(SLIDE_PROPS[index].name, "background.mode")
        {
            entries[index].clear = same_name(SLIDE_PROPS[index].name, "background");
            entries[index].access = if entries[index].clear {
                WriteAccess::SetAndAdd(SlideSetter::Background)
            } else {
                WriteAccess::Set(SlideSetter::Background)
            };
        } else if same_name(SLIDE_PROPS[index].name, "layout") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::Layout);
        } else if same_name(SLIDE_PROPS[index].name, "layoutType") {
            entries[index].access = WriteAccess::Set(SlideSetter::Layout);
        } else if same_name(SLIDE_PROPS[index].name, "masterId") {
            entries[index].access = WriteAccess::Set(SlideSetter::MasterId);
            entries[index].constraint = crate::registry::Constraint::Int {
                min: 0x8000_0000,
                max: u32::MAX as i64,
            };
        } else if same_name(SLIDE_PROPS[index].name, "advanceClick") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::AdvanceClick);
        } else if same_name(SLIDE_PROPS[index].name, "advanceTime") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::AdvanceTime);
            entries[index].clear = true;
            entries[index].constraint = crate::registry::Constraint::Int {
                min: 0,
                max: litchi_ppt::slide_order::MAX_SLIDE_ADVANCE_MS as i64,
            };
        } else if same_name(SLIDE_PROPS[index].name, "transitionSpeed") {
            entries[index].access = WriteAccess::Set(SlideSetter::Speed);
        } else if same_name(SLIDE_PROPS[index].name, "notes") {
            entries[index].access = WriteAccess::Set(SlideSetter::Notes);
        } else if same_name(SLIDE_PROPS[index].name, "transition") {
            entries[index].access = WriteAccess::SetAndAdd(SlideSetter::Transition);
        }
        index += 1;
    }
    let mut body = PropSpec::new("text", ValueType::Text);
    body.access.get = false;
    entries[SLIDE_PROPS.len() + 1] = Entry {
        spec: body,
        access: WriteAccess::Add(SlideSetter::Body),
        constraint: crate::registry::Constraint::None,
        clear: false,
    };
    let mut source = PropSpec::new("duplicateFrom", ValueType::Int);
    source.access.get = false;
    entries[SLIDE_PROPS.len()] = Entry {
        spec: source,
        access: WriteAccess::Add(SlideSetter::DuplicateFrom),
        constraint: crate::registry::Constraint::Int {
            min: 1,
            max: u32::MAX as i64,
        },
        clear: false,
    };
    entries
}

pub(super) static SLIDE_WRITE_TABLE: crate::registry::Table<SlideSetter, SLIDE_WRITE_COUNT, 1> = {
    let entries = slide_write_entries();
    crate::registry::Table::new(
        entries,
        [crate::registry::Alias::of(&entries, "master", "masterId")],
    )
};
pub(crate) static SLIDE_CAPABILITY_PROPS: &[PropSpec] = &SLIDE_WRITE_TABLE.readable();

/// Setter key of the text-only notes and paragraph registries.
#[derive(Clone, Copy)]
pub(super) enum TextSetter {
    Text,
}

/// The one settable `text` entry of a notes or paragraph registry; `get`
/// follows whether the element's `format` lists the text.
const fn text_write_entries(readable: bool) -> [crate::registry::Entry<TextSetter>; 1] {
    use crate::registry::{Access as WriteAccess, Constraint, Entry};

    let mut spec = PropSpec::new("text", ValueType::Text);
    spec.access.get = readable;
    [Entry {
        spec,
        access: if readable {
            WriteAccess::SetAndAdd(TextSetter::Text)
        } else {
            WriteAccess::Set(TextSetter::Text)
        },
        constraint: Constraint::None,
        clear: true,
    }]
}

const _: () = assert!(NOTES_PROPS.len() == 1 && same_name(NOTES_PROPS[0].name, "text"));

pub(super) const NOTES_WRITE_TABLE: crate::registry::Table<TextSetter, 1, 0> =
    crate::registry::Table::new(text_write_entries(true), []);
pub(crate) static NOTES_CAPABILITY_PROPS: &[PropSpec] = &{
    let mut direction = PARAGRAPH_FORMAT_TABLE.readable()[1];
    let mut lang = RUN_WRITE_TABLE.readable()[11];
    direction.access.get = false;
    direction.access.add = true;
    lang.access.get = false;
    [NOTES_WRITE_TABLE.readable()[0], direction, lang]
};

const fn text_body_write_entries<const N: usize>(
    props: &[PropSpec],
) -> [crate::registry::Entry<TextSetter>; N] {
    let mut entries = [text_write_entries(false)[0]; N];
    let mut i = 0;
    while i < props.len() {
        entries[i] = crate::registry::Entry::read(props[i]);
        i += 1;
    }
    entries
}

const PARAGRAPH_WRITE_COUNT: usize = PARAGRAPH_PROPS.len() + 1;
pub(super) const PARAGRAPH_WRITE_TABLE: crate::registry::Table<
    TextSetter,
    PARAGRAPH_WRITE_COUNT,
    0,
> = crate::registry::Table::new(text_body_write_entries(PARAGRAPH_PROPS), []);
pub(crate) static PARAGRAPH_CAPABILITY_PROPS: &[PropSpec] = &{
    let mut props = body_capabilities(PARAGRAPH_WRITE_TABLE.readable());
    let mut i = 0;
    while i < props.len() {
        props[i].access.add = props[i].access.set;
        i += 1;
    }
    props
};

// A border is a separate line shape. Keep its setters out of the
// per-cell property projection, which only reads the rectangle.
static BORDERS: &[(&str, litchi_ppt::slide_order::TableEdge)] = {
    use litchi_ppt::slide_order::TableEdge::*;
    &[
        ("border.left", Left),
        ("border.top", Top),
        ("border.right", Right),
        ("border.bottom", Bottom),
        ("border.all", All),
        ("border.horizontal", Horizontal),
        ("border.vertical", Vertical),
    ]
};

const fn set_only(mut spec: PropSpec, setter: ShapeSetter) -> crate::registry::Entry<ShapeSetter> {
    spec.access.get = false;
    let mut entry = crate::registry::Entry::read(spec);
    entry.access = crate::registry::Access::Set(setter);
    entry
}

const fn borders(entries: &mut [crate::registry::Entry<ShapeSetter>], start: usize, count: usize) {
    let mut i = 0;
    while i < count {
        entries[start + i] = set_only(
            PropSpec::new(BORDERS[i].0, ValueType::Text),
            ShapeSetter::Border(BORDERS[i].1),
        );
        i += 1;
    }
}

const CELL_WRITE_COUNT: usize = CELL_PROPS.len() + 5 + 1;
const fn cell_entries() -> [crate::registry::Entry<ShapeSetter>; CELL_WRITE_COUNT] {
    let mut entries = shape_write_entries(CELL_PROPS, Kind::Cell);
    borders(&mut entries, CELL_PROPS.len(), 5);
    let mut index = 0;
    while index < CELL_PROPS.len() {
        if same_name(CELL_PROPS[index].name, "textDirection") {
            entries[index] = crate::registry::Entry::read(CELL_PROPS[index]);
        } else if same_name(CELL_PROPS[index].name, "colspan")
            || same_name(CELL_PROPS[index].name, "rowspan")
        {
            entries[index].access = crate::registry::Access::Set(ShapeSetter::Drawing);
            entries[index].constraint = crate::registry::Constraint::Int {
                min: 1,
                max: litchi_ppt::writer::MAX_TABLE_DIMENSION as i64,
            };
        } else {
            entries[index].access = crate::registry::Access::Set(ShapeSetter::Drawing);
            entries[index].constraint = drawing_constraint(CELL_PROPS[index].name);
        }
        index += 1;
    }
    entries
}
pub(super) static CELL_WRITE_TABLE: crate::registry::Table<ShapeSetter, CELL_WRITE_COUNT, 0> =
    crate::registry::Table::new(cell_entries(), []);
pub(crate) const CELL_CAPABILITY_PROPS: &[PropSpec] =
    &body_capabilities(CELL_WRITE_TABLE.readable());

/// Comment assignments, as the PPTX comment registry: `text`,
/// `x` and `y` are settable; `author` (required), `initials` and `date` are
/// given when the comment is added; `index` is assigned.
#[derive(Clone, Copy)]
pub(super) enum CommentSetter {
    Text,
    Author,
    Initials,
    Date,
    X,
    Y,
}

const fn comment_write_entries() -> [crate::registry::Entry<CommentSetter>; COMMENT_PROPS.len()] {
    use crate::registry::{Access as WriteAccess, Constraint, Entry};

    let mut entries = [Entry::read(COMMENT_PROPS[0]); COMMENT_PROPS.len()];
    let mut index = 0;
    while index < COMMENT_PROPS.len() {
        let spec = COMMENT_PROPS[index];
        let access = if same_name(spec.name, "text") {
            Some(WriteAccess::SetAndAdd(CommentSetter::Text))
        } else if same_name(spec.name, "author") {
            Some(WriteAccess::Add(CommentSetter::Author))
        } else if same_name(spec.name, "initials") {
            Some(WriteAccess::Add(CommentSetter::Initials))
        } else if same_name(spec.name, "date") {
            Some(WriteAccess::Add(CommentSetter::Date))
        } else if same_name(spec.name, "x") {
            Some(WriteAccess::SetAndAdd(CommentSetter::X))
        } else if same_name(spec.name, "y") {
            Some(WriteAccess::SetAndAdd(CommentSetter::Y))
        } else {
            None
        };
        entries[index] = match access {
            Some(access) => Entry {
                spec,
                access,
                constraint: if same_name(spec.name, "author") {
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

pub(super) const COMMENT_WRITE_TABLE: crate::registry::Table<
    CommentSetter,
    { COMMENT_PROPS.len() },
    0,
> = crate::registry::Table::new(comment_write_entries(), []);
pub(crate) const COMMENT_CAPABILITY_PROPS: &[PropSpec] = &COMMENT_WRITE_TABLE.readable();

/// Hyperlink assignments: `link` (alias `url`) and `tooltip`
/// on `add` and `set`, as the PPTX registry.
#[derive(Clone, Copy)]
pub(super) enum HyperlinkSetter {
    Link,
    Tooltip,
}

const fn hyperlink_write_entries() -> [crate::registry::Entry<HyperlinkSetter>; 2] {
    use crate::registry::{Access as WriteAccess, Constraint, Entry};
    [
        Entry {
            spec: HYPERLINK_PROPS[0],
            access: WriteAccess::SetAndAdd(HyperlinkSetter::Link),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: HYPERLINK_PROPS[1],
            access: WriteAccess::SetAndAdd(HyperlinkSetter::Tooltip),
            constraint: Constraint::None,
            clear: true,
        },
    ]
}

pub(super) const HYPERLINK_WRITE_TABLE: crate::registry::Table<HyperlinkSetter, 2, 1> =
    crate::registry::Table::new(
        hyperlink_write_entries(),
        [crate::registry::Alias {
            name: "url",
            entry: 0,
        }],
    );
pub(crate) const HYPERLINK_CAPABILITY_PROPS: &[PropSpec] = &HYPERLINK_WRITE_TABLE.readable();

/// Run assignments: the write-only `text` key and the
/// character formatting and proofing language of the run.
#[derive(Clone, Copy)]
pub(super) enum RunSetter {
    Language,
    Font,
    Baseline,
    Text,
    Size,
    Bold,
    Italic,
    Underline,
    Color,
}

const RUN_WRITE_COUNT: usize = RUN_PROPS.len() + 1;
const fn run_write_entries() -> [crate::registry::Entry<RunSetter>; RUN_WRITE_COUNT] {
    use crate::registry::{Access as WriteAccess, Constraint, Entry};

    let mut entries = [Entry::read(RUN_PROPS[0]); RUN_WRITE_COUNT];
    let mut index = 0;
    while index < RUN_PROPS.len() {
        let spec = RUN_PROPS[index];
        let setter = if same_name(spec.name, "font")
            || same_name(spec.name, "font.latin")
            || same_name(spec.name, "font.ea")
        {
            Some(RunSetter::Font)
        } else if same_name(spec.name, "lang") {
            Some(RunSetter::Language)
        } else if same_name(spec.name, "baseline")
            || same_name(spec.name, "superscript")
            || same_name(spec.name, "subscript")
        {
            Some(RunSetter::Baseline)
        } else if same_name(spec.name, "size") {
            Some(RunSetter::Size)
        } else if same_name(spec.name, "bold") {
            Some(RunSetter::Bold)
        } else if same_name(spec.name, "italic") {
            Some(RunSetter::Italic)
        } else if same_name(spec.name, "underline") {
            Some(RunSetter::Underline)
        } else if same_name(spec.name, "color") {
            Some(RunSetter::Color)
        } else {
            None
        };
        entries[index] = match setter {
            Some(setter) => Entry {
                spec,
                access: WriteAccess::SetAndAdd(setter),
                constraint: if matches!(setter, RunSetter::Size) {
                    Constraint::Length {
                        min: crate::value::Length::from_points(1),
                        max: crate::value::Length::from_points(4000),
                    }
                } else {
                    Constraint::None
                },
                clear: false,
            },
            None => Entry::read(spec),
        };
        index += 1;
    }
    let mut text = PropSpec::new("text", ValueType::Text);
    text.access.get = false;
    entries[RUN_PROPS.len()] = Entry {
        spec: text,
        access: WriteAccess::SetAndAdd(RunSetter::Text),
        constraint: Constraint::None,
        clear: true,
    };
    entries
}

pub(super) const RUN_WRITE_TABLE: crate::registry::Table<RunSetter, RUN_WRITE_COUNT, 0> =
    crate::registry::Table::new(run_write_entries(), []);
pub(crate) const RUN_CAPABILITY_PROPS: &[PropSpec] = &link_capabilities(RUN_WRITE_TABLE.readable());

/// Equation assignments: `latex`, `omml` (write-only) or `mtef` (one of
/// them) on `add` and `set`; `add` also takes the frame's `x` and `y` and
/// the write-only text `size` the frame is sized for.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum EquationSetter {
    Latex,
    Omml,
    Mtef,
    X,
    Y,
    Size,
}

const EQUATION_WRITE_COUNT: usize = EQUATION_PROPS.len() + 2;
const fn equation_write_entries() -> [crate::registry::Entry<EquationSetter>; EQUATION_WRITE_COUNT]
{
    use crate::registry::{Access as WriteAccess, Constraint, Entry};

    let mut entries = [Entry::read(EQUATION_PROPS[0]); EQUATION_WRITE_COUNT];
    let mut index = 0;
    while index < EQUATION_PROPS.len() {
        let spec = EQUATION_PROPS[index];
        let access = if same_name(spec.name, "latex") {
            Some(WriteAccess::SetAndAdd(EquationSetter::Latex))
        } else if same_name(spec.name, "mtef") {
            Some(WriteAccess::SetAndAdd(EquationSetter::Mtef))
        } else if same_name(spec.name, "x") {
            Some(WriteAccess::Add(EquationSetter::X))
        } else if same_name(spec.name, "y") {
            Some(WriteAccess::Add(EquationSetter::Y))
        } else {
            None
        };
        entries[index] = match access {
            Some(access) => Entry {
                spec,
                access,
                constraint: if same_name(spec.name, "latex") || same_name(spec.name, "mtef") {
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
    let mut omml = PropSpec::new("omml", ValueType::Text);
    omml.access.get = false;
    entries[EQUATION_PROPS.len()] = Entry {
        spec: omml,
        access: WriteAccess::SetAndAdd(EquationSetter::Omml),
        constraint: Constraint::NotEmpty,
        clear: false,
    };
    let mut size = PropSpec::new("size", ValueType::Length(LengthSpec::FONT_SIZE));
    size.access.get = false;
    entries[EQUATION_PROPS.len() + 1] = Entry {
        spec: size,
        access: WriteAccess::Add(EquationSetter::Size),
        constraint: Constraint::None,
        clear: false,
    };
    entries
}

pub(super) const EQUATION_WRITE_TABLE: crate::registry::Table<
    EquationSetter,
    EQUATION_WRITE_COUNT,
    0,
> = crate::registry::Table::new(equation_write_entries(), []);
pub(crate) const EQUATION_CAPABILITY_PROPS: &[PropSpec] =
    &crate::format::equation::projection::<EQUATION_WRITE_COUNT>(
        litchi_core::FileFormat::Ppt,
        &EQUATION_WRITE_TABLE.readable(),
    );

/// Readable subsets for a pre-97 file. These reuse the canonical property
/// types while leaving the native format's edit tables untouched.
pub(crate) fn legacy_props(kind: &str) -> Option<&'static [PropSpec]> {
    Some(match kind {
        "slide" => const { &[SLIDE_PROPS[0], SLIDE_PROPS[9], SLIDE_PROPS[13]] },
        "placeholder" => const { &[PLACEHOLDER_PROPS[1], PLACEHOLDER_PROPS[4]] },
        "run" => {
            const {
                &[
                    RUN_PROPS[0],
                    RUN_PROPS[1],
                    RUN_PROPS[2],
                    RUN_PROPS[3],
                    RUN_PROPS[4],
                    RUN_PROPS[6],
                ]
            }
        },
        "shape" | "paragraph" => &[],
        _ => return None,
    })
}
