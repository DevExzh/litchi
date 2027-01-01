//! The ODT element vocabulary, property tables and capability gaps: the one
//! static table path resolution, query compilation, the node view and the
//! capability report read.

mod character;
mod paragraph;
mod styles;

pub(crate) use character::{PARAGRAPH_CHARACTER, RUN_PROPS};
pub(crate) use paragraph::{HEADING_PROPS, PARAGRAPH_PROPS};
pub(crate) use styles::STYLE_PROPS;

use crate::node::spec::{
    Access, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::value::{ColorContext, LengthContext, LengthSpec, LengthStyle, Tokens, ValueType};

/// An ODT node kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Kind {
    /// The document root (`/`). Document properties also appear at
    /// `/metadata`. The original author falls back to the last editor
    /// when `meta:initial-creator` is absent. Dates and the
    /// editing cycle count are read-only. Page settings address the first
    /// master page in declaration order. Changing its layout affects every
    /// master using that layout and all paragraphs using those masters.
    /// Changing orientation rotates dimensions unless supplied explicitly.
    /// Missing dimensions use A4. A body `text:section` has independent
    /// margins and columns. Explicit column widths are preserved.
    Document,
    /// The text body (`/body`, `office:text`).
    Body,
    /// A paragraph (`p`, `text:p`).
    Paragraph,
    /// A heading (`h`, `text:h`).
    Heading,
    /// A run: a `text:span`, or character data directly in a paragraph,
    /// heading or hyperlink (`r`).
    Run,
    /// A hyperlink (`text:a`).
    Hyperlink,
    /// A list (`text:list`).
    List,
    /// A list item or list header (`listItem`).
    ListItem,
    /// A table (`tbl`, `table:table`).
    Table,
    /// A table row (`tr`).
    Row,
    /// A table cell (`tc`), covered cells included.
    Cell,
    /// A section (`text:section`).
    Section,
    /// A frame (`draw:frame`).
    Frame,
    /// An image (`picture`, `draw:image`).
    Picture,
    /// A text box (`draw:text-box`).
    TextBox,
    /// A footnote (`text:note`).
    Footnote,
    /// An endnote (`text:note`).
    Endnote,
    /// A comment (`office:annotation`).
    Comment,
    /// A bookmark (`text:bookmark`, `text:bookmark-start`).
    Bookmark,
    /// The common styles (`/styles`).
    Styles,
    /// One common style (`/styles/<name>`).
    Style,
    /// The document properties (`/metadata`).
    Metadata,
    /// A header region (`/header[N]`), shared by the pages that use its master page.
    Header,
    /// A footer region (`/footer[N]`), shared by the pages that use its master page.
    Footer,
    /// The list styles (`/numbering`).
    Numbering,
    /// A list style as a list definition (`/numbering/abstractNum[N]`).
    AbstractNum,
    /// A list style as a list instance (`/numbering/num[N]`).
    Num,
    /// A list level (`/numbering/abstractNum[N]/level[L]`).
    Level,
    /// A body text field (`/field[N]`).
    Field,
    /// A table of contents (`/toc[N]`, `text:table-of-content`).
    Toc,
    /// A tab stop of a paragraph's automatic style (`p[N]/tab[M]`).
    Tab,
    /// A drawing shape (`/body/shape[N]`).
    Shape,
    /// A formula object (`/body/equation[N]`).
    Equation,
    /// A declared table column (`tbl[N]/col[C]`).
    Column,
    /// A body ruby annotation in content order. `/ruby[N]` excludes headers and footers.
    Ruby,
    /// A hard page or column break of a paragraph.
    Break,
    /// A packaged chart in a body frame.
    Chart,
    /// A packaged object in a body frame.
    Ole,
    /// A tracked change in declaration order (`/revision[N]`).
    Revision,
}

impl Kind {
    /// The unified element kind of this kind.
    #[must_use]
    pub fn element_kind(self) -> crate::vocab::ElementKind {
        SPEC.elements[self as usize].element
    }
    /// The OfficeCLI type name.
    #[must_use]
    pub const fn type_name(self) -> &'static str {
        match self {
            Self::Document => "document",
            Self::Body => "body",
            Self::Paragraph => "paragraph",
            Self::Heading => "heading",
            Self::Run => "run",
            Self::Hyperlink => "hyperlink",
            Self::List => "list",
            Self::ListItem => "listItem",
            Self::Table => "table",
            Self::Row => "row",
            Self::Cell => "cell",
            Self::Section => "section",
            Self::Frame => "frame",
            Self::Picture => "picture",
            Self::TextBox => "textbox",
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
            Self::Comment => "comment",
            Self::Bookmark => "bookmark",
            Self::Styles => "styles",
            Self::Style => "style",
            Self::Metadata => "metadata",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::Numbering => "numbering",
            Self::AbstractNum => "abstractNum",
            Self::Num => "num",
            Self::Level => "level",
            Self::Field => "field",
            Self::Toc => "toc",
            Self::Tab => "tab",
            Self::Shape => "shape",
            Self::Equation => "equation",
            Self::Column => "column",
            Self::Revision => "revision",
            Self::Ruby => "ruby",
            Self::Break => "break",
            Self::Chart => "chart",
            Self::Ole => "ole",
        }
    }

    /// Whether the kind is a part (headers and footers, numbering, fields,
    /// tables of contents, tab stops, shapes, equations and columns). Parts
    /// are reached by path and by queries that name them; the generic views
    /// of the root, the body, paragraphs and tables list the structural
    /// kinds only, as before.
    pub(crate) const fn is_part(self) -> bool {
        (self as u8) > (Self::Metadata as u8)
    }

    /// The adapter kind of a leaf body kind.
    pub(crate) const fn of(kind: litchi_odt::body::Kind) -> Option<Self> {
        use litchi_odt::body::Kind as L;
        Some(match kind {
            L::Body => Self::Body,
            L::Paragraph => Self::Paragraph,
            L::Heading => Self::Heading,
            L::Span | L::Text => Self::Run,
            L::Hyperlink => Self::Hyperlink,
            L::List => Self::List,
            L::ListItem => Self::ListItem,
            L::Table => Self::Table,
            L::Row => Self::Row,
            L::Cell | L::CoveredCell => Self::Cell,
            L::Section => Self::Section,
            L::Frame => Self::Frame,
            L::Image => Self::Picture,
            L::TextBox => Self::TextBox,
            L::Footnote => Self::Footnote,
            L::Endnote => Self::Endnote,
            L::Annotation => Self::Comment,
            L::Bookmark => Self::Bookmark,
            _ => return None,
        })
    }

    /// The number of kinds, for per-kind counters.
    pub(crate) const COUNT: usize = Self::Revision as usize + 1;
    /// The structural kinds, `Document` through `Metadata`; the parts
    /// follow them.
    pub(crate) const STRUCTURAL: usize = Self::Metadata as usize + 1;
}

impl ElementKind for Kind {
    const VOCABULARY: &'static Vocabulary = &vocabulary::ODT;
    const ROOT: Self = Self::Document;

    fn from_name(name: &str) -> Option<Self> {
        Some(match name {
            "document" => Self::Document,
            "body" => Self::Body,
            "p" => Self::Paragraph,
            "h" => Self::Heading,
            "r" => Self::Run,
            "hyperlink" => Self::Hyperlink,
            "list" => Self::List,
            "listItem" => Self::ListItem,
            "tbl" => Self::Table,
            "tr" => Self::Row,
            "tc" => Self::Cell,
            "section" => Self::Section,
            "frame" => Self::Frame,
            "picture" => Self::Picture,
            "textbox" => Self::TextBox,
            "footnote" => Self::Footnote,
            "endnote" => Self::Endnote,
            "comment" => Self::Comment,
            "bookmark" => Self::Bookmark,
            "styles" => Self::Styles,
            "style" => Self::Style,
            "metadata" => Self::Metadata,
            "header" => Self::Header,
            "footer" => Self::Footer,
            "numbering" => Self::Numbering,
            "abstractNum" => Self::AbstractNum,
            "num" => Self::Num,
            "level" => Self::Level,
            "field" => Self::Field,
            "toc" => Self::Toc,
            "tab" => Self::Tab,
            "shape" => Self::Shape,
            "equation" => Self::Equation,
            "col" => Self::Column,
            "revision" => Self::Revision,
            "ruby" => Self::Ruby,
            "break" => Self::Break,
            "chart" => Self::Chart,
            "ole" => Self::Ole,
            _ => return None,
        })
    }

    fn name(self) -> &'static str {
        match self {
            Self::Document => "document",
            Self::Body => "body",
            Self::Paragraph => "p",
            Self::Heading => "h",
            Self::Run => "r",
            Self::Hyperlink => "hyperlink",
            Self::List => "list",
            Self::ListItem => "listItem",
            Self::Table => "tbl",
            Self::Row => "tr",
            Self::Cell => "tc",
            Self::Section => "section",
            Self::Frame => "frame",
            Self::Picture => "picture",
            Self::TextBox => "textbox",
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
            Self::Comment => "comment",
            Self::Bookmark => "bookmark",
            Self::Styles => "styles",
            Self::Style => "style",
            Self::Metadata => "metadata",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::Numbering => "numbering",
            Self::AbstractNum => "abstractNum",
            Self::Num => "num",
            Self::Level => "level",
            Self::Field => "field",
            Self::Toc => "toc",
            Self::Tab => "tab",
            Self::Shape => "shape",
            Self::Equation => "equation",
            Self::Column => "col",
            Self::Revision => "revision",
            Self::Ruby => "ruby",
            Self::Break => "break",
            Self::Chart => "chart",
            Self::Ole => "ole",
        }
    }

    fn public_identity(self, key: &str) -> bool {
        self == Self::Revision && key.eq_ignore_ascii_case("id")
    }

    fn ordinal(self) -> u8 {
        self as u8
    }
}

/// Paragraph alignment: `start`/`end` read as `left`/`right`.
pub(crate) static ALIGN: Tokens =
    Tokens::new("alignment", &["left", "center", "right", "justify"], &[]);

/// Frame anchoring (`text:anchor-type`).
pub(crate) static ANCHOR: Tokens = Tokens::new(
    "anchor",
    &["paragraph", "char", "as-char", "page", "frame"],
    &[],
);

/// Note classes.
pub(crate) static NOTE_CLASS: Tokens = Tokens::new("note class", &["footnote", "endnote"], &[]);

/// Paragraph spacing, printed in points.
pub(crate) const SPACING: LengthSpec = LengthSpec::new(LengthContext::Extent, LengthStyle::Points);
/// Signed paragraph offsets, printed in points.
pub(crate) const SIGNED: LengthSpec = LengthSpec::new(LengthContext::Emu, LengthStyle::Points);

const fn prop(name: &'static str, ty: ValueType, get: bool, set: bool, add: bool) -> PropSpec {
    PropSpec {
        name,
        ty,
        access: Access { get, set, add },
        raw: false,
        admission: crate::registry::Admission::NONE,
    }
}

const fn read(name: &'static str, ty: ValueType) -> PropSpec {
    prop(name, ty, true, false, false)
}

pub(super) const fn write(name: &'static str, ty: ValueType) -> PropSpec {
    prop(name, ty, true, true, false)
}

const fn create(name: &'static str, ty: ValueType) -> PropSpec {
    prop(name, ty, true, true, true)
}

const COLOR: ValueType = ValueType::Color(ColorContext::Word);
const SIZE: ValueType = ValueType::Length(LengthSpec::FONT_SIZE);

pub(crate) static HYPERLINK_PROPS: &[PropSpec] = &[
    create("text", ValueType::Text),
    create("url", ValueType::Text),
    create("tooltip", ValueType::Text),
    create("tgtFrame", ValueType::Text),
    link_format("anchor", ValueType::Text),
    link_format("rStyle", ValueType::Text),
    link_format("color", COLOR),
    link_format("font", ValueType::Text),
    link_format("size", SIZE),
    link_format("underline", ValueType::Token(&styles::UNDERLINE)),
    link_format("bold", ValueType::Bool),
    link_format("italic", ValueType::Bool),
];

/// Written with a new hyperlink, then set on the runs in it.
const fn link_format(name: &'static str, ty: ValueType) -> PropSpec {
    prop(name, ty, true, false, true)
}

pub(crate) const LIST_PROPS: &[PropSpec] = &[read("style", ValueType::Text)];

pub(crate) const LIST_ITEM_PROPS: &[PropSpec] = &[create("text", ValueType::Text)];

const TABLE_LENGTH: ValueType = ValueType::Length(LengthSpec::new(
    LengthContext::WordSpacing,
    LengthStyle::Points,
));

pub(crate) static TABLE_PROPS: &[PropSpec] = &[
    write("name", ValueType::Text),
    prop("rows", ValueType::Int, true, false, true),
    prop("cols", ValueType::Int, true, false, true),
    create("style", ValueType::Text),
    create("width", ValueType::Text),
    create("align", ValueType::Text),
    create("indent", TABLE_LENGTH),
    create("colWidths", ValueType::Text),
    prop("padding", TABLE_LENGTH, false, true, true),
    prop("border.all", ValueType::Text, false, true, true),
    prop("border.top", ValueType::Text, false, true, true),
    prop("border.bottom", ValueType::Text, false, true, true),
    prop("border.left", ValueType::Text, false, true, true),
    prop("border.right", ValueType::Text, false, true, true),
    prop("border.horizontal", ValueType::Text, false, true, true),
    prop("border.vertical", ValueType::Text, false, true, true),
];

pub(crate) static ROW_PROPS: &[PropSpec] = &[
    read("cells", ValueType::Int),
    create("height", TABLE_LENGTH),
    create("height.exact", TABLE_LENGTH),
    create("cantSplit", ValueType::Bool),
    create("header", ValueType::Bool),
];

pub(crate) static CELL_PROPS: &[PropSpec] = &[
    create("text", ValueType::Text),
    read("colspan", ValueType::Int),
    read("rowspan", ValueType::Int),
    read("covered", ValueType::Bool),
    read("valueType", ValueType::Text),
    create("shading", COLOR),
    create("valign", ValueType::Text),
    create("fill", COLOR),
    create("padding", TABLE_LENGTH),
    create("padding.top", TABLE_LENGTH),
    create("padding.bottom", TABLE_LENGTH),
    create("padding.left", TABLE_LENGTH),
    create("padding.right", TABLE_LENGTH),
    create("border.all", ValueType::Text),
    create("border.top", ValueType::Text),
    create("border.bottom", ValueType::Text),
    create("border.left", ValueType::Text),
    create("border.right", ValueType::Text),
    create("border.tl2br", ValueType::Text),
    create("border.tr2bl", ValueType::Text),
    cell_text(PARAGRAPH_PROPS[2]),
    cell_text(RUN_PROPS[2]),
    cell_text(RUN_PROPS[3]),
    cell_text(RUN_PROPS[4]),
    cell_text(RUN_PROPS[5]),
    cell_text(RUN_PROPS[6]),
    cell_text(RUN_PROPS[7]),
    cell_text(RUN_PROPS[8]),
    cell_text(RUN_PROPS[9]),
    create("value", ValueType::Scalar),
    create("formula", ValueType::Text),
    prop("type", ValueType::Text, false, true, true),
];

const fn cell_text(mut spec: PropSpec) -> PropSpec {
    spec.access.add = true;
    spec
}

/// The leaf property at a table, row or cell formatting index.
pub(super) fn table_key(kind: Kind, index: usize) -> Option<litchi_odt::body::TableProperty> {
    use litchi_odt::body::TableProperty::{self as P, *};
    static TABLE: &[P] = &[Width, Align, Indent, ColumnWidths];
    static ROW: &[P] = &[Height, ExactHeight, KeepTogether, Header];
    static CELL: &[P] = &[
        Fill,
        VerticalAlign,
        Fill,
        Padding,
        PaddingTop,
        PaddingBottom,
        PaddingLeft,
        PaddingRight,
        Border,
        BorderTop,
        BorderBottom,
        BorderLeft,
        BorderRight,
        DiagonalDown,
        DiagonalUp,
    ];
    let (keys, start) = match kind {
        Kind::Table => (TABLE, 4),
        Kind::Row => (ROW, 1),
        Kind::Cell => (CELL, 5),
        _ => return None,
    };
    keys.get(index.checked_sub(start)?).copied()
}

pub(crate) const SECTION_PROPS: &[PropSpec] = &[
    create("name", ValueType::Text),
    write("protected", ValueType::Bool),
    write("hidden", ValueType::Bool),
];

pub(crate) const FRAME_PROPS: &[PropSpec] = &[
    write("name", ValueType::Text),
    write("width", ValueType::Length(LengthSpec::EXTENT)),
    write("height", ValueType::Length(LengthSpec::EXTENT)),
    write("x", ValueType::Length(LengthSpec::POSITION)),
    write("y", ValueType::Length(LengthSpec::POSITION)),
    write("anchor", ValueType::Token(&ANCHOR)),
];

mod drawing;
pub(crate) use drawing::{CHART, OLE, PICTURE_PROPS, TEXT_BOX_PROPS};

pub(crate) static NOTE_PROPS: &[PropSpec] = &[
    create("text", ValueType::Text),
    read("citation", ValueType::Text),
    read("class", ValueType::Token(&NOTE_CLASS)),
    RUN_PROPS[8],
    RUN_PROPS[6],
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[7],
    create("underline", ValueType::Token(&styles::UNDERLINE)),
    create("direction", ValueType::Token(&super::document::DIRECTION)),
    create("align", ValueType::Token(&STORY_ALIGN)),
    RUN_PROPS[16],
    RUN_PROPS[15],
    RUN_PROPS[14],
    RUN_PROPS[17],
    RUN_PROPS[18],
    RUN_PROPS[19],
];

pub(crate) static BREAK_PROPS: &[PropSpec] = &[
    create("breakType", ValueType::Token(&super::write::breaks::HARD)),
    prop(
        "type",
        ValueType::Token(&super::write::breaks::HARD),
        false,
        false,
        true,
    ),
];

pub(crate) static COMMENT_PROPS: &[PropSpec] = &[
    create("text", ValueType::Text),
    create("author", ValueType::Text),
    create("date", ValueType::Text),
    create("initials", ValueType::Text),
    create("done", ValueType::Bool),
    read("id", ValueType::Int),
    prop("parentId", ValueType::Int, true, false, true),
    prop("runStart", ValueType::Int, true, false, true),
    prop("range", ValueType::Bool, true, false, true),
    prop("runEnd", ValueType::Int, true, false, true),
    prop("endParagraph", ValueType::Int, true, false, true),
    read("anchoredTo", ValueType::Text),
];

pub(crate) const BOOKMARK_PROPS: &[PropSpec] = &[create("name", ValueType::Text)];

pub(crate) static METADATA_PROPS: &[PropSpec] = &[
    write("title", ValueType::Text).clearable(),
    write("subject", ValueType::Text).clearable(),
    write("description", ValueType::Text).clearable(),
    write("author", ValueType::Text).clearable(),
    write("lastModifiedBy", ValueType::Text).clearable(),
    write("language", ValueType::Text).clearable(),
    write("keywords", ValueType::List).clearable(),
    read("created", ValueType::Text),
    read("modified", ValueType::Text),
    read("application", ValueType::Text),
    read("revisionNumber", ValueType::Text),
];

/// Header and footer page kinds, as DOCX names them.
pub(crate) static STORY_TYPE: Tokens = Tokens::new("type", &["default", "even", "first"], &[]);

pub(crate) use crate::format::word::numbering::MULTI_LEVEL_TYPE;

/// A level's label alignment (`fo:text-align` of the level properties).
pub(crate) static LEVEL_JUSTIFICATION: Tokens = Tokens::new(
    "level justification",
    &["left", "center", "right"],
    &[("end", 2), ("start", 0)],
);

/// What follows a level's label (`text:label-followed-by`).
pub(crate) static LEVEL_SUFFIX: Tokens =
    Tokens::new("level suffix", &["tab", "space", "nothing"], &[("none", 2)]);

/// A tab stop's alignment (`style:type`), under the `ST_TabJc` spelling.
pub(crate) static TAB_VAL: Tokens = Tokens::new(
    "tab alignment",
    &["left", "center", "right", "decimal"],
    &[("char", 3)],
);

/// A tab stop's leader, under the `ST_TabTlc` spelling.
pub(crate) static TAB_LEADER: Tokens = Tokens::new(
    "tab leader",
    &["none", "dot", "hyphen", "underscore", "middleDot"],
    &[],
);

/// Text wrapping around a shape (`style:wrap`), under the DOCX spelling.
pub(crate) static SHAPE_WRAP: Tokens =
    Tokens::new("shape wrap", &["topAndBottom", "square", "through"], &[]);

/// How an equation sits in its paragraph.
pub(crate) static EQUATION_MODE: Tokens = Tokens::new("equation mode", &["display", "inline"], &[]);

const fn raw(name: &'static str, ty: ValueType) -> PropSpec {
    PropSpec {
        name,
        ty,
        access: Access {
            get: true,
            set: false,
            add: false,
        },
        raw: true,
        admission: crate::registry::Admission::NONE,
    }
}

/// A header or footer region: its text, the pages it shows on and its
/// master page.
pub(crate) static STORY_PROPS: &[PropSpec] = &[
    create("text", ValueType::Text),
    create("type", ValueType::Token(&STORY_TYPE)),
    read("masterPage", ValueType::Text),
    create("align", ValueType::Token(&STORY_ALIGN)),
    create("direction", ValueType::Token(&super::document::DIRECTION)),
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[6],
    RUN_PROPS[7],
    RUN_PROPS[8],
    prop("field", ValueType::Token(&STORY_FIELD), true, false, true),
];

static STORY_ALIGN: Tokens = Tokens::new(
    "alignment",
    &["left", "center", "right", "justify"],
    &[("both", 3), ("end", 2), ("start", 0)],
);
pub(super) static FIELD_NAMES: [&str; 7] = [
    "page", "numpages", "date", "author", "title", "time", "filename",
];
static STORY_FIELD: Tokens = Tokens::new(
    "story field",
    &FIELD_NAMES,
    &[("pagenum", 0), ("pagenumber", 0)],
);

/// `/numbering`: the numbers of list definitions and instances.
pub(crate) static NUMBERING_PROPS: &[PropSpec] = &[
    read("abstractNumCount", ValueType::Int),
    read("numCount", ValueType::Int),
];

/// A list style as a list definition. Its `id` is its index, a raw
/// identity.
pub(crate) static ABSTRACT_NUM_PROPS: &[PropSpec] = &[
    raw("id", ValueType::Int),
    prop(
        "type",
        ValueType::Token(&MULTI_LEVEL_TYPE),
        true,
        false,
        true,
    ),
    prop("name", ValueType::Text, true, false, true),
    read("styleName", ValueType::Text),
    prop("format", ValueType::Text, false, false, true),
    prop("text", ValueType::Text, false, false, true),
    prop("start", ValueType::Int, false, false, true),
    prop("indent", ValueType::Int, false, false, true),
];

/// A list style as a list instance: ODF lists name their style directly,
/// so every style is one instance of itself.
pub(crate) static NUM_PROPS: &[PropSpec] = &[
    raw("id", ValueType::Int),
    read("abstractNumId", ValueType::Int),
];

/// A list level, in the DOCX level order; `indent` and `hanging` are
/// integer twips.
pub(crate) static LEVEL_PROPS: &[PropSpec] = &[
    raw("ilvl", ValueType::Int),
    write("start", ValueType::Int),
    write("format", ValueType::Text),
    write("lvlText", ValueType::Text),
    write("justification", ValueType::Token(&LEVEL_JUSTIFICATION)),
    write("suff", ValueType::Token(&LEVEL_SUFFIX)),
    write("indent", ValueType::Int),
    write("hanging", ValueType::Int),
    write("font", ValueType::Text),
    write("size", SIZE),
    write("color", COLOR),
    write("bold", ValueType::Bool),
    write("italic", ValueType::Bool),
];

pub(super) static REVIEW_ACTION: Tokens =
    Tokens::new("revision action", &["accept", "reject"], &[]);
pub(super) static REVISION_PROPS: &[PropSpec] = &[
    read("type", ValueType::Text),
    read("author", ValueType::Text),
    read("date", ValueType::Text),
    read("id", ValueType::Text),
    read("text", ValueType::Text),
    prop(
        "action",
        ValueType::Token(&REVIEW_ACTION),
        false,
        true,
        false,
    ),
];

static RUBY_POSITION: Tokens = Tokens::new("ruby position", &["above", "below"], &[]);
static RUBY_ALIGN: Tokens = Tokens::new(
    "ruby alignment",
    &[
        "left",
        "center",
        "right",
        "distribute-letter",
        "distribute-space",
    ],
    &[],
);

pub(crate) const RUBY_PROPS: &[PropSpec] = &[
    write("base", ValueType::Text),
    write("text", ValueType::Text),
    write("style", ValueType::Text),
    write("textStyle", ValueType::Text),
    write("rubyPosition", ValueType::Token(&RUBY_POSITION)),
    write("rubyAlign", ValueType::Token(&RUBY_ALIGN)),
];

/// A text field: its Word field type (the ODF element name when Word has
/// none), name, format, lock and whether it shows a result.
pub(crate) const FIELD_PROPS: &[PropSpec] = &[
    read("fieldType", ValueType::Text),
    read("name", ValueType::Text),
    read("format", ValueType::Text),
    read("fldLock", ValueType::Bool),
    read("evaluated", ValueType::Bool),
    read("element", ValueType::Text),
];

/// A table of contents, from its source and entry templates.
pub(crate) static TOC_PROPS: &[PropSpec] = &[
    create("levels", ValueType::Text),
    create("title", ValueType::Text),
    create("hyperlinks", ValueType::Bool),
    create("pageNumbers", ValueType::Bool),
    read("name", ValueType::Text),
    create("leader", ValueType::Token(&TAB_LEADER)),
    prop("count", ValueType::Int, false, false, true),
];

/// A tab stop: position in twips, alignment and leader.
pub(crate) const TAB_PROPS: &[PropSpec] = &[
    create("pos", ValueType::Int),
    create("val", ValueType::Token(&TAB_VAL)),
    create("leader", ValueType::Token(&TAB_LEADER)),
];

/// A drawing shape: geometry, name, extent, position, anchoring, wrapping,
/// fill and outline.
pub(crate) const SHAPE_PROPS: &[PropSpec] = &[
    read("geometry", ValueType::Text),
    read("name", ValueType::Text),
    read("width", ValueType::Length(LengthSpec::EXTENT)),
    read("height", ValueType::Length(LengthSpec::EXTENT)),
    read("anchor.x", ValueType::Length(LengthSpec::POSITION)),
    read("anchor.y", ValueType::Length(LengthSpec::POSITION)),
    read("anchor", ValueType::Token(&ANCHOR)),
    read("wrap", ValueType::Token(&SHAPE_WRAP)),
    read("fill", COLOR),
    read("line.color", COLOR),
    read("line.width", ValueType::Length(LengthSpec::EXTENT)),
];

/// An equation (a formula object): its MathML converted to LaTeX, how it
/// sits in its paragraph, and its frame. Its text is the StarMath (or
/// MathML token) text.
pub(crate) const EQUATION_PROPS: &[PropSpec] = &[
    read("latex", ValueType::Text),
    read("mode", ValueType::Token(&EQUATION_MODE)),
    read("name", ValueType::Text),
    read("width", ValueType::Length(LengthSpec::EXTENT)),
    read("height", ValueType::Length(LengthSpec::EXTENT)),
];

/// A declared table column: its width.
pub(crate) const COLUMN_PROPS: &[PropSpec] =
    &[read("width", ValueType::Length(LengthSpec::EXTENT))];

use Kind as K;

/// Kinds that hold block content.
const BLOCK_PARENTS: &[Kind] = &[
    K::Body,
    K::Section,
    K::Cell,
    K::TextBox,
    K::Footnote,
    K::Endnote,
    K::Comment,
    K::ListItem,
];
/// Kinds that hold inline content.
const INLINE_PARENTS: &[Kind] = &[K::Paragraph, K::Heading, K::Hyperlink];
const FRAME_PARENTS: &[Kind] = &[
    K::Body,
    K::Section,
    K::Cell,
    K::TextBox,
    K::Footnote,
    K::Endnote,
    K::Comment,
    K::ListItem,
    K::Paragraph,
    K::Heading,
    K::Hyperlink,
];
const BLOCKS: &[Kind] = &[
    K::Paragraph,
    K::Heading,
    K::List,
    K::Table,
    K::Section,
    K::Frame,
];
/// The body's blocks and the parts listed under it.
const BODY_CHILDREN: &[Kind] = &[
    K::Paragraph,
    K::Heading,
    K::List,
    K::Table,
    K::Section,
    K::Frame,
    K::Shape,
    K::Equation,
    K::Chart,
    K::Ole,
];
/// A paragraph's inline content and its tab stops.
const PARAGRAPH_CHILDREN: &[Kind] = &[
    K::Run,
    K::Hyperlink,
    K::Bookmark,
    K::Footnote,
    K::Endnote,
    K::Comment,
    K::Frame,
    K::Tab,
    K::Break,
];

const fn element(
    kind: Kind,
    name: &'static str,
    aliases: &'static [&'static str],
    parents: &'static [Kind],
    children: &'static [Kind],
    paths: &'static [&'static str],
    props: &'static [PropSpec],
) -> ElementSpec<Kind> {
    ElementSpec {
        kind,
        element: crate::vocab::kind_of(name),
        aliases,
        parents,
        children,
        identities: &[],
        paths,
        props,
        gap: None,
    }
}

/// The one static table shared by path resolution, query compilation and the
/// node-view projection.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: Kind::Document,
    elements: &[
        element(
            K::Document,
            "document",
            &["document"],
            &[],
            &[
                K::Body,
                K::Styles,
                K::Metadata,
                K::Header,
                K::Footer,
                K::Numbering,
                K::Field,
                K::Toc,
                K::Ruby,
                K::Revision,
            ],
            &["/"],
            super::document::PROPS,
        ),
        element(
            K::Body,
            "body",
            &["body"],
            &[K::Document],
            BODY_CHILDREN,
            &["/body"],
            &[],
        ),
        element(
            K::Paragraph,
            "paragraph",
            &["p", "paragraph"],
            BLOCK_PARENTS,
            PARAGRAPH_CHILDREN,
            &["/body/p[N]"],
            PARAGRAPH_PROPS,
        ),
        element(
            K::Heading,
            "heading",
            &["h", "heading"],
            BLOCK_PARENTS,
            PARAGRAPH_CHILDREN,
            &["/body/h[N]"],
            HEADING_PROPS,
        ),
        element(
            K::Run,
            "run",
            &["r", "run", "span"],
            INLINE_PARENTS,
            &[],
            &["/body/p[N]/r[N]"],
            RUN_PROPS,
        ),
        element(
            K::Hyperlink,
            "hyperlink",
            &["hyperlink"],
            INLINE_PARENTS,
            &[
                K::Run,
                K::Hyperlink,
                K::Bookmark,
                K::Footnote,
                K::Endnote,
                K::Comment,
                K::Frame,
            ],
            &["/body/p[N]/hyperlink[N]"],
            HYPERLINK_PROPS,
        ),
        element(
            K::List,
            "list",
            &["list"],
            &[
                K::Body,
                K::Section,
                K::Cell,
                K::TextBox,
                K::Footnote,
                K::Endnote,
                K::Comment,
                K::ListItem,
            ],
            &[K::ListItem],
            &["/body/list[N]"],
            LIST_PROPS,
        ),
        element(
            K::ListItem,
            "listItem",
            &["li", "listitem"],
            &[K::List],
            &[K::Paragraph, K::Heading, K::List],
            &["/body/list[N]/listItem[N]"],
            LIST_ITEM_PROPS,
        ),
        element(
            K::Table,
            "table",
            &["table", "tbl"],
            &[
                K::Body,
                K::Section,
                K::Cell,
                K::TextBox,
                K::Footnote,
                K::Endnote,
                K::Comment,
                K::ListItem,
            ],
            &[K::Row, K::Column],
            &["/body/tbl[N]"],
            TABLE_PROPS,
        ),
        element(
            K::Row,
            "row",
            &["row", "tr"],
            &[K::Table],
            &[K::Cell],
            &["/body/tbl[N]/tr[N]"],
            ROW_PROPS,
        ),
        element(
            K::Cell,
            "cell",
            &["cell", "tc"],
            &[K::Row],
            BLOCKS,
            &["/body/tbl[N]/tr[N]/tc[N]"],
            CELL_PROPS,
        ),
        element(
            K::Section,
            "section",
            &["section"],
            &[
                K::Body,
                K::Section,
                K::Cell,
                K::TextBox,
                K::Footnote,
                K::Endnote,
                K::Comment,
                K::ListItem,
            ],
            BLOCKS,
            &["/body/section[N]"],
            SECTION_PROPS,
        ),
        element(
            K::Frame,
            "frame",
            &["frame"],
            FRAME_PARENTS,
            &[K::Picture, K::TextBox],
            &["/body/p[N]/frame[N]"],
            FRAME_PROPS,
        ),
        element(
            K::Picture,
            "picture",
            &["image", "img", "picture"],
            &[K::Frame],
            &[],
            &["/body/p[N]/frame[N]/picture[N]"],
            PICTURE_PROPS,
        ),
        element(
            K::TextBox,
            "textbox",
            &["textbox"],
            &[K::Frame],
            BLOCKS,
            &["/body/p[N]/frame[N]/textbox"],
            TEXT_BOX_PROPS,
        ),
        element(
            K::Footnote,
            "footnote",
            &["footnote"],
            INLINE_PARENTS,
            BLOCKS,
            &["/body/p[N]/footnote[N]"],
            NOTE_PROPS,
        ),
        element(
            K::Endnote,
            "endnote",
            &["endnote"],
            INLINE_PARENTS,
            BLOCKS,
            &["/body/p[N]/endnote[N]"],
            NOTE_PROPS,
        ),
        element(
            K::Comment,
            "comment",
            &["annotation", "comment"],
            INLINE_PARENTS,
            BLOCKS,
            &["/body/p[N]/comment[N]"],
            COMMENT_PROPS,
        ),
        ElementSpec {
            identities: &["name"],
            ..element(
                K::Bookmark,
                "bookmark",
                &["bookmark"],
                INLINE_PARENTS,
                &[],
                &[
                    "/body/p[N]/bookmark[N]",
                    "/body/p[N]/bookmark[@name=<name>]",
                ],
                BOOKMARK_PROPS,
            )
        },
        element(
            K::Styles,
            "styles",
            &["styles"],
            &[K::Document],
            &[K::Style],
            &["/styles"],
            &[],
        ),
        element(
            K::Style,
            "style",
            &["style"],
            &[K::Styles],
            &[],
            &["/styles/<name>"],
            STYLE_PROPS,
        ),
        element(
            K::Metadata,
            "metadata",
            &["metadata"],
            &[K::Document],
            &[],
            &["/metadata"],
            METADATA_PROPS,
        ),
        ElementSpec {
            identities: &["type"],
            ..element(
                K::Header,
                "header",
                &["header"],
                &[K::Document],
                &[],
                &["/header[N]"],
                STORY_PROPS,
            )
        },
        ElementSpec {
            identities: &["type"],
            ..element(
                K::Footer,
                "footer",
                &["footer"],
                &[K::Document],
                &[],
                &["/footer[N]"],
                STORY_PROPS,
            )
        },
        element(
            K::Numbering,
            "numbering",
            &["numbering"],
            &[K::Document],
            &[K::AbstractNum, K::Num],
            &["/numbering"],
            NUMBERING_PROPS,
        ),
        ElementSpec {
            identities: &["id"],
            ..element(
                K::AbstractNum,
                "abstractNum",
                &["abstractnum"],
                &[K::Numbering],
                &[K::Level],
                &["/numbering/abstractNum[N]"],
                ABSTRACT_NUM_PROPS,
            )
        },
        ElementSpec {
            identities: &["id"],
            ..element(
                K::Num,
                "num",
                &["num"],
                &[K::Numbering],
                &[],
                &["/numbering/num[N]"],
                NUM_PROPS,
            )
        },
        ElementSpec {
            identities: &["ilvl"],
            ..element(
                K::Level,
                "level",
                &["level", "lvl"],
                &[K::AbstractNum],
                &[],
                &["/numbering/abstractNum[N]/level[L]"],
                LEVEL_PROPS,
            )
        },
        element(
            K::Field,
            "field",
            &["field"],
            &[K::Document],
            &[],
            &["/field[N]"],
            FIELD_PROPS,
        ),
        element(
            K::Toc,
            "toc",
            &["tableofcontents", "toc"],
            &[K::Document],
            &[],
            &["/toc[N]"],
            TOC_PROPS,
        ),
        element(
            K::Tab,
            "tab",
            &["tab"],
            &[K::Paragraph, K::Heading],
            &[],
            &["/body/p[N]/tab[M]"],
            TAB_PROPS,
        ),
        element(
            K::Shape,
            "shape",
            &["shape"],
            &[K::Body],
            &[],
            &["/body/shape[N]"],
            SHAPE_PROPS,
        ),
        element(
            K::Equation,
            "equation",
            &["equation", "math"],
            &[K::Body],
            &[],
            &["/body/equation[N]"],
            EQUATION_PROPS,
        ),
        element(
            K::Column,
            "column",
            &["col", "column"],
            &[K::Table],
            &[],
            &["/body/tbl[N]/col[C]"],
            COLUMN_PROPS,
        ),
        element(
            K::Ruby,
            "ruby",
            &["ruby"],
            &[K::Document],
            &[],
            &["/ruby[N]"],
            RUBY_PROPS,
        ),
        element(
            K::Break,
            "break",
            &["br", "break", "pagebreak"],
            &[K::Paragraph, K::Heading],
            &[],
            &["/body/p[N]/break[M]"],
            BREAK_PROPS,
        ),
        element(
            K::Chart,
            "chart",
            &["chart"],
            &[K::Body],
            &[],
            &["/body/chart[N]"],
            CHART,
        ),
        element(
            K::Ole,
            "ole",
            &["embed", "object", "ole", "oleobject"],
            &[K::Body],
            &[],
            &["/body/ole[N]"],
            OLE,
        ),
        ElementSpec {
            identities: &["id", "type"],
            ..element(
                K::Revision,
                "revision",
                &["revision"],
                &[K::Document],
                &[],
                &["/revision[N]", "/revision", "/revision[@type=X]"],
                REVISION_PROPS,
            )
        },
    ],
    gaps: &[
        read_gap("group"),
        GapSpec {
            subject: Subject::ElementWire("formfield"),
            code: crate::Code::UnsupportedCapability,
            follow_up: "follow-up: ODT form controls as formfield nodes and their writes",
            reason: "the ODT body index skips office:forms and its controls",
        },
        read_gap("settings"),
        GapSpec {
            subject: Subject::ElementWire("sdt"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: content controls are DOCX-only",
            reason: "OpenDocument text has no structured document tags",
        },
        GapSpec {
            subject: Subject::ElementWire("watermark"),
            code: crate::Code::UnsupportedCapability,
            follow_up: "follow-up: the ODT header text-art watermark",
            reason: "a watermark is a header drawing shape the region reads do not project",
        },
        // OfficeCLI Word elements the navigator refuses as `ABSENT`: typed
        // gaps, so `capabilities()` lists them.
        GapSpec {
            subject: Subject::ElementWire("bookmarkEnd"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: not an OpenDocument text element",
            reason: "a bookmark is one node over its start and end (text:bookmark-start, text:bookmark-end); a standalone end marker is not an element",
        },
        GapSpec {
            subject: Subject::ElementWire("permStart"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: not an OpenDocument text element",
            reason: "OpenDocument text has no editing-permission ranges",
        },
        GapSpec {
            subject: Subject::ElementWire("ptab"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: not an OpenDocument text element",
            reason: "OpenDocument text has no positional tabs",
        },
        GapSpec {
            subject: Subject::ElementWire("fieldChar"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: not an OpenDocument text element",
            reason: "an OpenDocument field is one element; there are no field-character runs",
        },
        GapSpec {
            subject: Subject::ElementWire("instrText"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: not an OpenDocument text element",
            reason: "an OpenDocument field is one element; there are no field-instruction runs",
        },
        GapSpec {
            subject: Subject::ElementWire("series"),
            code: crate::Code::UnsupportedPath,
            follow_up: "ODT chart children",
            reason: "extract the chart to inspect its series",
        },
        GapSpec {
            subject: Subject::ElementWire("axis"),
            code: crate::Code::UnsupportedPath,
            follow_up: "ODT chart children",
            reason: "extract the chart to inspect its axes",
        },
        GapSpec {
            subject: Subject::ElementWire("diagram"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: out of scope",
            reason: "OfficeCLI's diagram renders Mermaid text into shapes or a picture; rendering is outside the unified API",
        },
    ],
};

check_format_spec!(SPEC);

const _: () = {
    assert!(SPEC.elements.len() == Kind::COUNT);
    assert!(
        SPEC.elements.len() <= 128,
        "a query kind set holds 128 kinds"
    );
};

const fn read_gap(element: &'static str) -> GapSpec {
    GapSpec {
        subject: Subject::ElementWire(element),
        code: crate::Code::UnsupportedCapability,
        follow_up: "ODT body index",
        reason: "the ODT body index does not model this element yet",
    }
}

/// Canonical names of the Word family that ODT has no concept of.
pub(crate) const ABSENT: &[&str] = &[
    "axis",
    "bookmarkEnd",
    "comments",
    "customXml",
    "endnotes",
    "fieldChar",
    "footnotes",
    "instrText",
    "permStart",
    "ptab",
    "sdt",
    "series",
    "theme",
];

/// Canonical element names whose properties `set` writes.
pub(crate) const SETTABLE: &[&str] = &[
    "bookmark",
    "break",
    "comment",
    "document",
    "endnote",
    "footer",
    "footnote",
    "frame",
    "h",
    "header",
    "hyperlink",
    "level",
    "listItem",
    "metadata",
    "p",
    "picture",
    "r",
    "revision",
    "ruby",
    "section",
    "style",
    "tab",
    "tbl",
    "tc",
    "textbox",
    "toc",
    "tr",
];

/// Canonical element names `add` creates.
pub(crate) const ADDABLE: &[&str] = &[
    "abstractNum",
    "bookmark",
    "break",
    "col",
    "comment",
    "endnote",
    "footer",
    "footnote",
    "h",
    "header",
    "hyperlink",
    "list",
    "listItem",
    "p",
    "picture",
    "r",
    "section",
    "style",
    "tab",
    "tbl",
    "tc",
    "textbox",
    "toc",
    "tr",
];

/// Canonical element names `remove` deletes.
pub(crate) const REMOVABLE: &[&str] = &[
    "bookmark",
    "chart",
    "col",
    "comment",
    "endnote",
    "footnote",
    "frame",
    "h",
    "hyperlink",
    "list",
    "listItem",
    "ole",
    "p",
    "picture",
    "r",
    "section",
    "style",
    "tab",
    "tbl",
    "tc",
    "textbox",
    "toc",
    "tr",
];

const fn operation_gap(
    verb: &'static str,
    element: &'static str,
    context: &'static str,
    follow_up: &'static str,
    reason: &'static str,
) -> GapSpec {
    GapSpec {
        subject: Subject::OperationWire {
            verb,
            element,
            context,
        },
        code: crate::Code::UnsupportedCapability,
        follow_up,
        reason,
    }
}

/// The write operations the ODT adapter refuses, with their follow-ups.
pub(crate) static WRITE_GAPS: [GapSpec; 5] = [
    operation_gap(
        "add",
        "frame",
        "drawing-resources",
        "ODT drawing and media edits",
        "add a picture or text box to a paragraph to create a frame, then set the frame properties",
    ),
    operation_gap(
        "set",
        "run",
        "clear-formatting",
        "ODT formatting removal",
        "a null value cannot remove a character or paragraph property; set the property's off value instead",
    ),
    operation_gap(
        "set",
        "document",
        "signed-or-encrypted-package",
        "editing of signed and encrypted ODF packages",
        "the leaf preserves signed and encrypted packages only as exact no-ops; changed writes are refused",
    ),
    operation_gap(
        "add",
        "document",
        "flat-odf-input",
        "flat ODF package members",
        "a single-XML .fodt is edited through the leaf's packaged projection and republished element by element; an edit that adds a package member (an embedded object) or changes a part's root has no flat form and is refused",
    ),
    operation_gap(
        "create",
        "document",
        "template",
        "use Flavor::Document",
        "ODT template creation (.ott) is not supported",
    ),
];
