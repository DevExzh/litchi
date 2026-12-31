//! The OpenDocument presentation vocabulary of the unified adapter.
//!
//! ODP shares the presentation family's paths with PPTX and PPT. The table
//! lists every presentation concept ODF has; the ones the adapter cannot
//! answer yet carry a typed gap, and the concepts ODF lacks altogether
//! (SmartArt, slide zoom, threaded comments and replies, 3D models and
//! themes) are `ABSENT` in the navigator, so naming them is
//! `unsupported_path`. Property tables list only values the scene index or
//! the leaf projection answers.

use crate::Code;
use crate::node::spec::{
    Access, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::value::{ColorContext, LengthSpec, ValueType};
use litchi_odp::scene::ShowAttribute;

/// A node kind in an OpenDocument presentation.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(u8)]
#[non_exhaustive]
pub enum Kind {
    /// The presentation root (`/`).
    Presentation,
    /// A `draw:page` (`/slide[N]`).
    Slide,
    /// A text frame or drawing shape (`/slide[N]/shape[N]`).
    Shape,
    /// A presentation placeholder (`presentation:class`), addressed among
    /// shapes.
    Placeholder,
    /// An image frame.
    Picture,
    /// A table frame.
    Table,
    /// A table row.
    Row,
    /// A table cell.
    Cell,
    /// A chart object frame.
    Chart,
    /// A `draw:g` group.
    Group,
    /// A line or connector.
    Connector,
    /// An embedded object frame.
    Ole,
    /// A plugin (audio or video) frame.
    Media,
    /// A video plugin frame, addressed among media.
    Video,
    /// An audio plugin frame, addressed among media.
    Audio,
    /// A paragraph of a text story.
    Paragraph,
    /// A run of a paragraph.
    Run,
    /// A `text:line-break` of a paragraph.
    LineBreak,
    /// A shape's click action or a link run's target.
    Hyperlink,
    /// A slide's speaker notes.
    Notes,
    /// A slide annotation.
    Comment,
    /// A formula object frame, addressed among objects.
    Equation,
    /// A master page.
    SlideMaster,
    /// A presentation page layout.
    SlideLayout,
    /// The notes master (gap).
    NotesMaster,
    /// The notes page as a slide (gap).
    NoteSlide,
    /// An animation (gap).
    Animation,
    /// A chart series.
    Series,
    /// A chart axis.
    Axis,
    /// A declared table column.
    Col,
}

impl Kind {
    /// The unified element kind of this kind.
    #[must_use]
    pub fn element_kind(self) -> crate::vocab::ElementKind {
        SPEC.elements[self as usize].element
    }
    /// Every kind, in the ordinal order of [`SPEC`].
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
        Self::Ole,
        Self::Media,
        Self::Video,
        Self::Audio,
        Self::Paragraph,
        Self::Run,
        Self::LineBreak,
        Self::Hyperlink,
        Self::Notes,
        Self::Comment,
        Self::Equation,
        Self::SlideMaster,
        Self::SlideLayout,
        Self::NotesMaster,
        Self::NoteSlide,
        Self::Animation,
        Self::Series,
        Self::Axis,
        Self::Col,
    ];

    pub(crate) const COUNT: usize = Self::ALL.len();

    pub(crate) const fn spec(self) -> &'static ElementSpec<Self> {
        &SPEC.elements[self as usize]
    }

    /// The canonical path segment.
    #[must_use]
    pub const fn name(self) -> &'static str {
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
            "embed" | "object" | "ole" | "oleobject" => Self::Ole,
            "media" => Self::Media,
            "video" => Self::Video,
            "audio" => Self::Audio,
            "p" | "paragraph" => Self::Paragraph,
            "r" | "run" => Self::Run,
            "br" | "linebreak" => Self::LineBreak,
            "hlink" | "hyperlink" => Self::Hyperlink,
            "notes" => Self::Notes,
            "comment" => Self::Comment,
            "equation" | "math" => Self::Equation,
            "slideMaster" | "slidemaster" => Self::SlideMaster,
            "layout" | "slideLayout" | "slidelayout" => Self::SlideLayout,
            "notesMaster" | "notesmaster" => Self::NotesMaster,
            "noteSlide" | "noteslide" => Self::NoteSlide,
            "animate" | "animation" => Self::Animation,
            "series" => Self::Series,
            "axis" => Self::Axis,
            "col" | "column" => Self::Col,
            _ => return None,
        })
    }

    fn name(self) -> &'static str {
        self.spec().name()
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

/// Append the property declarations from a table of native attributes.
pub(super) const fn extend<T: Copy, const N: usize>(
    base: &[PropSpec],
    extra: &[(T, PropSpec)],
) -> [PropSpec; N] {
    let mut props = [base[0]; N];
    let mut i = 0;
    while i < N {
        props[i] = if i < base.len() {
            base[i]
        } else {
            extra[i - base.len()].1
        };
        i += 1;
    }
    props
}

pub(super) static SHOW: &[(ShowAttribute, PropSpec)] = &[
    (
        ShowAttribute::Endless,
        PropSpec::new("show.loop", ValueType::Bool),
    ),
    (
        ShowAttribute::Animations,
        PropSpec::new("show.animation", ValueType::Bool),
    ),
    (
        ShowAttribute::ForceManual,
        PropSpec::new("show.useTimings", ValueType::Bool),
    ),
    (
        ShowAttribute::TransitionOnClick,
        PropSpec::new("show.transitionOnClick", ValueType::Bool),
    ),
    (
        ShowAttribute::StartPage,
        PropSpec::new("show.startPage", ValueType::Text),
    ),
    (
        ShowAttribute::Pause,
        PropSpec::new("show.pause", ValueType::Text),
    ),
];

pub(super) static ROOT: &[PropSpec] = &[
    PropSpec::new("slideCount", ValueType::Int),
    PropSpec::new("title", ValueType::Text).clearable(),
    PropSpec::new("author", ValueType::Text).clearable(),
    PropSpec::new("subject", ValueType::Text).clearable(),
    PropSpec::new("keywords", ValueType::List).clearable(),
    PropSpec::new("description", ValueType::Text).clearable(),
    PropSpec::new("lastModifiedBy", ValueType::Text).clearable(),
];

pub(super) static PRESENTATION_PROPS: &[PropSpec] = &{
    let mut props = extend::<ShowAttribute, { ROOT.len() + SHOW.len() }>(ROOT, SHOW);
    let mut i = 1;
    while i < props.len() {
        props[i].access.set = true;
        i += 1;
    }
    props
};

/// A `draw:page`.
pub(crate) static SLIDE_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("slideNumber", ValueType::Int),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("layout", ValueType::Text),
    PropSpec::new("master", ValueType::Text),
    PropSpec::new("text", ValueType::Text),
    PropSpec::new("notes", ValueType::Text),
];

// The read view borrows the capability tables without the trailing
// write-only text entry. These inputs only build the registry.
pub(crate) static SHAPE_PROPS: &[PropSpec] = &extend::<
    _,
    { SHAPE_BASE.len() + super::graphic::SHAPE.len() },
>(SHAPE_BASE, super::graphic::SHAPE);
pub(crate) static SHAPE_BASE: &[PropSpec] =
    &extend::<_, { SHAPE_PLAIN.len() + super::text::SHAPE.len() }>(SHAPE_PLAIN, super::text::SHAPE);
pub(super) static SHAPE_PLAIN: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    raw("id", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("link", ValueType::Text),
    PropSpec::new("shapeType", ValueType::Text),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("description", ValueType::Text),
    PropSpec::new("placeholderType", ValueType::Text),
    PropSpec::new("isTitle", ValueType::Bool),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("zorder", ValueType::Int),
    PropSpec::new("style", ValueType::Text),
    // The formatting every run of the shape's text shares.
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    length("size", LengthSpec::FONT_SIZE),
    PropSpec::new("color", ValueType::Color(ColorContext::Word)),
    PropSpec::new("font", ValueType::Text),
];

/// An image, chart, embedded-object or media frame.
pub(crate) const FRAME_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    raw("id", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("source", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("zorder", ValueType::Int),
];

/// A table frame.
pub(super) static TABLE_BASE: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    raw("id", ValueType::Text),
    PropSpec::new("rows", ValueType::Int),
    PropSpec::new("cols", ValueType::Int),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("zorder", ValueType::Int),
    PropSpec::new("style", ValueType::Text),
];

/// A group or a line/connector.
pub(crate) const GROUP_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    raw("id", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("zorder", ValueType::Int),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("description", ValueType::Text),
];

/// A table cell.
pub(super) static CELL_BASE: &[PropSpec] = &[
    PropSpec::new("colSpan", ValueType::Int),
    PropSpec::new("rowSpan", ValueType::Int),
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    length("size", LengthSpec::FONT_SIZE),
    PropSpec::new("color", ValueType::Color(ColorContext::Word)),
    PropSpec::new("font", ValueType::Text),
];

/// Story formatting in cache order. Each element exposes its own subset.
pub(crate) const CHARACTER_KEYS: &[&str] = &[
    "bold",
    "italic",
    "underline",
    "size",
    "color",
    "font",
    "strike",
    "align",
];

/// A paragraph: its text is the node text.
pub(crate) static PARAGRAPH_PROPS: &[PropSpec] = &extend::<
    _,
    { PARAGRAPH_PLAIN.len() + super::text::PARAGRAPH.len() },
>(PARAGRAPH_PLAIN, super::text::PARAGRAPH);
pub(super) static PARAGRAPH_PLAIN: &[PropSpec] = &[
    PropSpec::new("style", ValueType::Text),
    PropSpec::new("level", ValueType::Int),
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    length("size", LengthSpec::FONT_SIZE),
    PropSpec::new("color", ValueType::Color(ColorContext::Word)),
    PropSpec::new("font", ValueType::Text),
];

/// A run: its text is the node text.
pub(crate) static RUN_PROPS: &[PropSpec] =
    &extend::<_, { RUN_PLAIN.len() + super::text::RUN.len() }>(RUN_PLAIN, super::text::RUN);
pub(super) static RUN_PLAIN: &[PropSpec] = &[
    PropSpec::new("style", ValueType::Text),
    PropSpec::new("link", ValueType::Text),
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    length("size", LengthSpec::FONT_SIZE),
    PropSpec::new("color", ValueType::Color(ColorContext::Word)),
    PropSpec::new("font", ValueType::Text),
];

/// Speaker notes.
pub(crate) static NOTES_PROPS: &[PropSpec] =
    &extend::<_, { NOTES_PLAIN.len() + super::text::NOTES.len() }>(NOTES_PLAIN, super::text::NOTES);
pub(super) const NOTES_PLAIN: &[PropSpec] = &[
    PropSpec::new("text", ValueType::Text),
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    length("size", LengthSpec::FONT_SIZE),
    PropSpec::new("color", ValueType::Color(ColorContext::Word)),
    PropSpec::new("font", ValueType::Text),
];

/// An annotation.
pub(crate) const COMMENT_PROPS: &[PropSpec] = &[
    PropSpec::new("text", ValueType::Text),
    PropSpec::new("author", ValueType::Text),
    PropSpec::new("initials", ValueType::Text),
    PropSpec::new("date", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
];

/// A master page.
pub(crate) const MASTER_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("displayName", ValueType::Text),
    PropSpec::new("pageLayout", ValueType::Text),
];

/// A presentation page layout.
pub(crate) const LAYOUT_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("displayName", ValueType::Text),
];

/// A readable property `set` and `add` write.
const fn writable(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.set = true;
    spec.access.add = true;
    spec
}

/// A hyperlink: a shape's click action or a link run's target, as PPTX
/// names them.
pub(crate) const HYPERLINK_PROPS: &[PropSpec] = &[
    writable("link", ValueType::Text),
    writable("tooltip", ValueType::Text),
];

/// A video or audio plugin frame: the frame's keys, then the media.
pub(crate) const MEDIA_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    raw("id", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("source", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("zorder", ValueType::Int),
    PropSpec::new("mediaType", ValueType::Text),
    PropSpec::new("mimeType", ValueType::Text),
    PropSpec::new("loop", ValueType::Bool),
    PropSpec::new("mute", ValueType::Bool),
];

/// An equation (a formula object): its MathML converted to LaTeX and its
/// frame. Its text is the StarMath (or MathML token) text.
pub(crate) const EQUATION_PROPS: &[PropSpec] = &[
    raw("id", ValueType::Text),
    PropSpec::new("latex", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
];

/// A declared table column.
pub(crate) const COLUMN_PROPS: &[PropSpec] = &[length("width", LengthSpec::EXTENT)];

/// A chart series, with the ODC series keys.
pub(crate) const SERIES_PROPS: &[PropSpec] = &[
    PropSpec::new("values", ValueType::Text),
    PropSpec::new("nameRef", ValueType::Text),
    PropSpec::new("chartType", ValueType::Text),
    PropSpec::new("axis", ValueType::Text),
    PropSpec::new("pointCount", ValueType::Int),
];

/// A chart axis: its PPTX role, then the ODC axis keys.
pub(crate) const AXIS_PROPS: &[PropSpec] = &[
    PropSpec::new("role", ValueType::Text),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("dimension", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("categories", ValueType::Text),
    PropSpec::new("style", ValueType::Text),
];

const TREE_PARENTS: &[Kind] = &[Kind::Slide, Kind::Group];

const TREE: &[Kind] = &[
    Kind::Shape,
    Kind::Placeholder,
    Kind::Picture,
    Kind::Table,
    Kind::Chart,
    Kind::Group,
    Kind::Connector,
    Kind::Ole,
    Kind::Media,
    Kind::Video,
    Kind::Audio,
    Kind::Equation,
];

const SHAPE_IDS: &[&str] = &["id", "name"];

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
    paths: &'static [&'static str],
    gap: &'static GapSpec,
) -> ElementSpec<Kind> {
    ElementSpec {
        kind,
        element: crate::vocab::kind_of(name),
        aliases,
        parents,
        children: &[],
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

static NOTES_MASTER_GAP: GapSpec = element_gap(
    "notesMaster",
    "ODP notes master",
    "the master page's presentation:notes is not projected as a node",
);
static NOTE_SLIDE_GAP: GapSpec = element_gap(
    "noteSlide",
    "ODP notes pages",
    "speaker notes are exposed as /slide[N]/notes; the notes page's drawing objects are not nodes",
);
static ANIMATION_GAP: GapSpec = element_gap(
    "animation",
    "ODP animation nodes",
    "the leaf keeps slide animation trees inert; they are not projected as nodes",
);

/// A PresentationML concept ODF has no counterpart of.
const fn pptx_only(element: &'static str) -> GapSpec {
    GapSpec {
        subject: Subject::ElementWire(element),
        code: Code::UnsupportedPath,
        follow_up: "none: a PresentationML-only concept",
        reason: "OpenDocument presentations have no themes, modern comments, 3D models or zoom frames",
    }
}

static STATS_FONT_GAP: GapSpec = GapSpec {
    subject: Subject::ViewWire("stats.fonts"),
    code: Code::UnsupportedCapability,
    follow_up: "ODP text styles",
    reason: "font usage comes from text styles, which the stats view does not resolve",
};

/// The OpenDocument presentation vocabulary.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: Kind::Presentation,
    elements: &[
        element(
            Kind::Presentation,
            "presentation",
            &["presentation"],
            &[],
            &[Kind::Slide, Kind::SlideMaster, Kind::SlideLayout],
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
                Kind::Ole,
                Kind::Media,
                Kind::Video,
                Kind::Audio,
                Kind::Notes,
                Kind::Comment,
                Kind::Equation,
                Kind::NoteSlide,
                Kind::Animation,
            ],
            &[],
            &["/slide[N]"],
            super::registry::SLIDE_CAPABILITY_PROPS,
        ),
        element(
            Kind::Shape,
            "shape",
            &["shape", "textbox", "title"],
            TREE_PARENTS,
            &[Kind::Paragraph, Kind::Hyperlink],
            SHAPE_IDS,
            &["/slide[N]/shape[N]"],
            super::registry::SHAPE_CAPABILITY_PROPS
                .split_at(super::registry::SHAPE_CAPABILITY_PROPS.len() - 1)
                .0,
        ),
        element(
            Kind::Placeholder,
            "placeholder",
            &["ph", "placeholder"],
            TREE_PARENTS,
            &[Kind::Paragraph],
            SHAPE_IDS,
            &["/slide[N]/placeholder[N]", "/slide[N]/placeholder[TYPE]"],
            super::registry::SHAPE_CAPABILITY_PROPS
                .split_at(super::registry::SHAPE_CAPABILITY_PROPS.len() - 1)
                .0,
        ),
        element(
            Kind::Picture,
            "picture",
            &["image", "img", "pic", "picture"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/picture[N]"],
            super::registry::PICTURE_PROPS,
        ),
        element(
            Kind::Table,
            "table",
            &["table"],
            TREE_PARENTS,
            &[Kind::Row, Kind::Col],
            SHAPE_IDS,
            &["/slide[N]/table[N]"],
            super::registry::TABLE_PROPS,
        ),
        element(
            Kind::Row,
            "tr",
            &["row", "tr"],
            &[Kind::Table],
            &[Kind::Cell],
            &[],
            &["/slide[N]/table[N]/tr[N]"],
            &[],
        ),
        element(
            Kind::Cell,
            "tc",
            &["cell", "tc"],
            &[Kind::Row],
            &[Kind::Paragraph],
            &[],
            &["/slide[N]/table[N]/tr[N]/tc[N]"],
            super::registry::CELL_PROPS,
        ),
        element(
            Kind::Chart,
            "chart",
            &["chart"],
            TREE_PARENTS,
            &[Kind::Series, Kind::Axis],
            SHAPE_IDS,
            &["/slide[N]/chart[N]"],
            super::registry::EMBEDDED_PROPS,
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
            super::registry::CONNECTOR_PROPS,
        ),
        element(
            Kind::Ole,
            "ole",
            &["embed", "object", "ole", "oleobject"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/ole[N]"],
            super::registry::EMBEDDED_PROPS,
        ),
        element(
            Kind::Media,
            "media",
            &["media"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/media[N]"],
            FRAME_PROPS,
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
            Kind::Paragraph,
            "paragraph",
            &["p", "paragraph"],
            &[Kind::Shape, Kind::Placeholder, Kind::Cell, Kind::Notes],
            &[Kind::Run, Kind::LineBreak],
            &[],
            &["/slide[N]/shape[N]/paragraph[N]"],
            super::registry::PARAGRAPH_CAPABILITY_PROPS
                .split_at(PARAGRAPH_PROPS.len())
                .0,
        ),
        element(
            Kind::Run,
            "run",
            &["r", "run"],
            &[Kind::Paragraph],
            &[Kind::Hyperlink],
            &[],
            &["/slide[N]/shape[N]/paragraph[N]/run[N]"],
            super::registry::RUN_CAPABILITY_PROPS
                .split_at(RUN_PROPS.len())
                .0,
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
            Kind::Notes,
            "notes",
            &["notes"],
            &[Kind::Slide],
            &[Kind::Paragraph],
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
            Kind::Equation,
            "equation",
            &["equation", "math"],
            TREE_PARENTS,
            &[],
            SHAPE_IDS,
            &["/slide[N]/equation[N]"],
            EQUATION_PROPS,
        ),
        element(
            Kind::SlideMaster,
            "slideMaster",
            &["slidemaster"],
            &[Kind::Presentation],
            &[],
            &[],
            &["/slidemaster[N]"],
            MASTER_PROPS,
        ),
        element(
            Kind::SlideLayout,
            "slideLayout",
            &["layout", "slidelayout"],
            &[Kind::Presentation],
            &[],
            &[],
            &["/slidelayout[N]"],
            LAYOUT_PROPS,
        ),
        gap(
            Kind::NotesMaster,
            "notesMaster",
            &["notesmaster"],
            &[],
            &["/notesMaster"],
            &NOTES_MASTER_GAP,
        ),
        gap(
            Kind::NoteSlide,
            "noteSlide",
            &["noteslide"],
            &[Kind::Slide],
            &["/slide[N]/noteSlide"],
            &NOTE_SLIDE_GAP,
        ),
        gap(
            Kind::Animation,
            "animation",
            &["animate", "animation"],
            &[Kind::Slide],
            &["/slide[N]/animation[N]"],
            &ANIMATION_GAP,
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
        element(
            Kind::Axis,
            "axis",
            &["axis"],
            &[Kind::Chart],
            &[],
            &["role"],
            &[
                "/slide[N]/chart[N]/axis[N]",
                "/slide[N]/chart[N]/axis[@role=ROLE]",
            ],
            AXIS_PROPS,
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
    ],
    gaps: &[
        STATS_FONT_GAP,
        pptx_only("theme"),
        pptx_only("modernComment"),
        pptx_only("model3d"),
        pptx_only("zoom"),
        // OfficeCLI's Mermaid `diagram`.
        GapSpec {
            subject: Subject::ElementWire("diagram"),
            code: Code::UnsupportedPath,
            follow_up: "none: out of scope",
            reason: "OfficeCLI's diagram renders Mermaid text into shapes or a picture; rendering is outside the unified API",
        },
    ],
};

check_format_spec!(SPEC);

const _: () = assert!(SPEC.elements.len() <= 128);
