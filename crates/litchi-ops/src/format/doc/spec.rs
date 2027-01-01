//! The source-backed DOC vocabulary exposed by the unified adapter: the main
//! story's paragraphs, runs and top-level tables, the header and footer
//! stories, notes and comments.

use crate::node::spec::{
    Access, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::value::{ColorContext, LengthContext, LengthSpec, LengthStyle, Tokens, ValueType};

/// A DOC node kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Kind {
    /// The document root (`/`).
    Document,
    /// The main story (`/body`).
    Body,
    /// An ordinary paragraph (`/body/p[N]`, or a paragraph of a cell, a
    /// header, a footer, a note or a comment).
    Paragraph,
    /// A character run of a paragraph (`p[N]/r[M]`).
    Run,
    /// A top-level main-story table (`/body/tbl[N]`).
    Table,
    /// A table row (`tr[N]`).
    Row,
    /// A table cell (`tc[N]`).
    Cell,
    /// A non-empty header story (`/header[N]`).
    Header,
    /// A non-empty footer story (`/footer[N]`).
    Footer,
    /// A footnote (`/footnote[N]`, the Nth in reference order).
    Footnote,
    /// An endnote (`/endnote[N]`, the Nth in reference order).
    Endnote,
    /// The comment collection (`/comments`).
    Comments,
    /// A comment (`/comments/comment[N]`).
    Comment,
    /// The stylesheet (`/styles`).
    Styles,
    /// A style (`/styles/<id or name>`).
    Style,
    /// The list tables (`/numbering`).
    Numbering,
    /// A list definition, an `LSTF` (`/numbering/abstractNum[N]`).
    AbstractNum,
    /// A list instance, an `LFO` (`/numbering/num[N]`).
    Num,
    /// A list level, an `LVL` (`/numbering/abstractNum[N]/level[L]`).
    Level,
    /// A main-story `HYPERLINK` field (`/body/p[N]/hyperlink[M]`).
    Hyperlink,
    /// A main-story bookmark (`/bookmark[N]`, `/bookmark[@name=X]`).
    Bookmark,
    /// A main-story field (`/field[N]`).
    Field,
    /// A main-story `TOC` field (`/toc[N]`).
    Toc,
    /// A section (`/section[N]`).
    Section,
    /// A paragraph tab stop (`/body/p[N]/tab[M]`).
    Tab,
    /// A manual page, column or line break (`/body/p[N]/break[M]`).
    Break,
    /// A text box in the body, a header or a footer.
    TextBox,
    /// A main-story floating shape anchor (`/body/shape[N]`).
    Shape,
    /// A MathType or Equation Editor object shown inline in a paragraph
    /// (`/body/p[N]/equation[M]`).
    Equation,
    /// An inline or floating picture of a paragraph.
    Picture,
    /// An embedded or linked object field.
    Ole,
    /// A main-story tracked text or formatting range.
    Revision,
    /// A stored legacy text, check box or drop-down form field.
    FormField,
    /// The same cell ordinal across the rows of a table.
    Column,
    /// A named header WordArt or picture.
    Watermark,
    /// A chart in an embedded Excel or Microsoft Graph object.
    Chart,
    /// A chart's data series.
    Series,
    /// A chart axis.
    Axis,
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
            Self::Run => "run",
            Self::Table => "table",
            Self::Row => "row",
            Self::Column => "column",
            Self::Cell => "cell",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
            Self::Comments => "comments",
            Self::Comment => "comment",
            Self::Styles => "styles",
            Self::Style => "style",
            Self::Numbering => "numbering",
            Self::AbstractNum => "abstractNum",
            Self::Num => "num",
            Self::Level => "level",
            Self::Hyperlink => "hyperlink",
            Self::Bookmark => "bookmark",
            Self::Field => "field",
            Self::Toc => "toc",
            Self::Section => "section",
            Self::Tab => "tab",
            Self::Break => "break",
            Self::TextBox => "textbox",
            Self::Shape => "shape",
            Self::Equation => "equation",
            Self::Picture => "picture",
            Self::Ole => "ole",
            Self::Watermark => "watermark",
            Self::Chart => "chart",
            Self::Series => "series",
            Self::Axis => "axis",
            Self::Revision => "revision",
            Self::FormField => "formfield",
        }
    }

    /// Whether the kind is one of the main-story structure kinds the generic
    /// views list. The parts and marks (styles, numbering, hyperlinks,
    /// bookmarks, fields, sections, tab stops, text boxes and shapes) are
    /// reached by path and query only, alongside the structural kinds.
    pub(crate) const fn is_structural(self) -> bool {
        (self as u8) <= (Self::Comment as u8)
            || matches!(self, Self::Ole | Self::Series | Self::Axis)
    }
}

impl ElementKind for Kind {
    const VOCABULARY: &'static Vocabulary = &vocabulary::DOC;
    const ROOT: Self = Self::Document;

    fn from_name(name: &str) -> Option<Self> {
        match name {
            "document" => Some(Self::Document),
            "body" => Some(Self::Body),
            "p" | "paragraph" => Some(Self::Paragraph),
            "r" | "run" => Some(Self::Run),
            "tbl" | "table" => Some(Self::Table),
            "tr" | "row" => Some(Self::Row),
            "col" | "column" => Some(Self::Column),
            "tc" | "cell" => Some(Self::Cell),
            "header" => Some(Self::Header),
            "footer" => Some(Self::Footer),
            "footnote" => Some(Self::Footnote),
            "endnote" => Some(Self::Endnote),
            "comments" => Some(Self::Comments),
            "comment" => Some(Self::Comment),
            "styles" => Some(Self::Styles),
            "style" => Some(Self::Style),
            "numbering" => Some(Self::Numbering),
            "abstractNum" | "abstractnum" => Some(Self::AbstractNum),
            "num" => Some(Self::Num),
            "level" | "lvl" => Some(Self::Level),
            "hyperlink" => Some(Self::Hyperlink),
            "bookmark" => Some(Self::Bookmark),
            "field" => Some(Self::Field),
            "toc" | "tableofcontents" => Some(Self::Toc),
            "section" => Some(Self::Section),
            "tab" => Some(Self::Tab),
            "break" | "br" | "pagebreak" => Some(Self::Break),
            "textbox" => Some(Self::TextBox),
            "shape" => Some(Self::Shape),
            "embed" | "object" | "ole" | "oleobject" => Some(Self::Ole),
            "picture" | "img" | "image" => Some(Self::Picture),
            "watermark" => Some(Self::Watermark),
            "chart" => Some(Self::Chart),
            "series" => Some(Self::Series),
            "axis" => Some(Self::Axis),
            "revision" => Some(Self::Revision),
            "formfield" => Some(Self::FormField),
            "equation" | "math" | "omath" | "oMath" => Some(Self::Equation),
            _ => None,
        }
    }

    fn name(self) -> &'static str {
        match self {
            Self::Document => "document",
            Self::Body => "body",
            Self::Paragraph => "p",
            Self::Run => "r",
            Self::Table => "tbl",
            Self::Row => "tr",
            Self::Column => "col",
            Self::Cell => "tc",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
            Self::Comments => "comments",
            Self::Comment => "comment",
            Self::Styles => "styles",
            Self::Style => "style",
            Self::Numbering => "numbering",
            Self::AbstractNum => "abstractNum",
            Self::Num => "num",
            Self::Level => "level",
            Self::Hyperlink => "hyperlink",
            Self::Bookmark => "bookmark",
            Self::Field => "field",
            Self::Toc => "toc",
            Self::Section => "section",
            Self::Tab => "tab",
            Self::Break => "break",
            Self::TextBox => "textbox",
            Self::Shape => "shape",
            Self::Equation => "equation",
            Self::Picture => "picture",
            Self::Ole => "ole",
            Self::Watermark => "watermark",
            Self::Chart => "chart",
            Self::Series => "series",
            Self::Axis => "axis",
            Self::Revision => "revision",
            Self::FormField => "formfield",
        }
    }

    fn ordinal(self) -> u8 {
        self as u8
    }
}

/// Paragraph alignment as the DOC paragraph properties store it.
pub(crate) static ALIGNMENT: Tokens = Tokens::new(
    "alignment",
    &[
        "left",
        "center",
        "right",
        "justify",
        "distribute",
        "mediumKashida",
        "indented",
        "highKashida",
        "lowKashida",
        "thaiDistribute",
    ],
    &[],
);

pub(crate) use crate::format::word::UNDERLINE;

/// Header and footer story kinds.
pub(crate) static STORY_TYPE: Tokens = Tokens::new("type", &["default", "even", "first"], &[]);

/// Nonnegative paragraph spacing, stored as twips and printed in points.
pub(crate) const SPACING: LengthSpec =
    LengthSpec::new(LengthContext::WordSpacing, LengthStyle::Points);

/// Signed paragraph indents, printed in points.
pub(crate) const SIGNED_POINTS: LengthSpec =
    LengthSpec::new(LengthContext::Emu, LengthStyle::Points);

const READ_SET: Access = Access {
    get: true,
    set: true,
    add: false,
};

const SET_ONLY: Access = Access {
    get: false,
    set: true,
    add: false,
};

const READ_SET_ADD: Access = Access {
    get: true,
    set: true,
    add: true,
};

const READ_ADD: Access = Access {
    get: true,
    set: false,
    add: true,
};

const SET_ADD_ONLY: Access = Access {
    get: false,
    set: true,
    add: true,
};

const ADD_ONLY: Access = Access {
    get: false,
    set: false,
    add: true,
};

const fn prop(name: &'static str, ty: ValueType, access: Access) -> PropSpec {
    PropSpec {
        name,
        ty,
        access,
        raw: false,
        admission: crate::registry::Admission::NONE,
    }
}

mod paragraph;
pub(crate) use paragraph::PARAGRAPH_PROPS;
pub(super) use paragraph::{FLAG_START, FLAGS};

/// A paragraph's list kind, as DOCX reports it.
pub(crate) static LIST_STYLE: Tokens = Tokens::new(
    "list style",
    &["bullet", "ordered", "none"],
    &[
        ("clear", 2),
        ("decimal", 1),
        ("remove", 2),
        ("ul", 0),
        ("unordered", 0),
    ],
);

pub(super) static VERT_ALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["baseline", "superscript", "subscript"],
    &[("sub", 2), ("super", 1)],
);

pub(super) const RUN_SCRIPT: usize = 23;

pub(crate) use run::RUN_PROPS;

mod table;
/// First text shortcut after the cell layout properties.
pub(super) const CELL_TEXT: usize = 21;
pub(crate) use table::{CELL_PROPS, COLUMN_PROPS, ROW_PROPS, TABLE_PROPS};

/// Header and footer properties, in [`super::node::NodeProps`] index order.
pub(crate) const STORY_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("type", ValueType::Token(&STORY_TYPE), READ_SET_ADD),
    prop("font", ValueType::Text, READ_SET_ADD),
    prop(
        "size",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET_ADD,
    ),
    prop("bold", ValueType::Bool, READ_SET_ADD),
    prop("italic", ValueType::Bool, READ_SET_ADD),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("align", ValueType::Token(&ALIGNMENT), READ_SET_ADD),
    prop("underline", ValueType::Token(&UNDERLINE), SET_ADD_ONLY),
    prop("direction", ValueType::Token(&DIRECTION), SET_ADD_ONLY),
    prop(
        "field",
        ValueType::Token(&crate::format::field_code::STORY_FIELD),
        ADD_ONLY,
    ),
];

mod note;
pub(crate) use note::{NOTE_PROPS, NOTE_TEXT};

/// Comment properties, in [`super::node::NodeProps`] index order.
pub(crate) static COMMENT_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("author", ValueType::Text, READ_SET_ADD),
    prop("initials", ValueType::Text, READ_SET_ADD),
    prop("date", ValueType::Text, READ_SET_ADD),
    read("anchoredTo", ValueType::Text),
    prop("range", ValueType::Bool, ADD_ONLY),
    prop("runStart", ValueType::Int, ADD_ONLY),
    prop("runEnd", ValueType::Int, ADD_ONLY),
    prop("endParagraph", ValueType::Int, ADD_ONLY),
    prop("start", ValueType::Int, ADD_ONLY),
    prop("end", ValueType::Int, ADD_ONLY),
];

/// Cell `vmerge` and `hmerge`, under the `ST_Merge` spelling.
pub(crate) static MERGE: Tokens = Tokens::new("merge", &["restart", "continue"], &[]);

/// A style's `type` (`StdfBase.stk`), under the `ST_StyleType` spelling.
pub(crate) static STYLE_TYPE: Tokens = Tokens::new(
    "style type",
    &["paragraph", "character", "table", "numbering"],
    &[("char", 1), ("para", 0)],
);

/// Highlight colors (`sprmCHighlight`), under the `ST_HighlightColor`
/// spelling.
pub(crate) static HIGHLIGHT: Tokens = Tokens::new(
    "highlight",
    &[
        "none",
        "black",
        "blue",
        "cyan",
        "green",
        "magenta",
        "red",
        "yellow",
        "white",
        "darkBlue",
        "darkCyan",
        "darkGreen",
        "darkMagenta",
        "darkRed",
        "darkYellow",
        "darkGray",
        "lightGray",
    ],
    &[],
);

pub(crate) use crate::format::word::numbering::{LEVEL_SUFFIX, MULTI_LEVEL_TYPE};

/// A tab stop's alignment (`TBD.jc`), under the `ST_TabJc` spelling.
pub(crate) static TAB_VAL: Tokens = Tokens::new(
    "tab alignment",
    &["left", "center", "right", "decimal", "bar", "num"],
    &[],
);

/// A tab stop's leader (`TBD.tlc`), under the `ST_TabTlc` spelling.
pub(crate) static TAB_LEADER: Tokens = Tokens::new(
    "tab leader",
    &["none", "dot", "hyphen", "underscore", "heavy", "middleDot"],
    &[],
);

/// A section's break kind (`sprmSBkc`), under the `ST_SectionMark` spelling.
pub(crate) static SECTION_TYPE: Tokens = Tokens::new(
    "section type",
    &[
        "continuous",
        "nextColumn",
        "nextPage",
        "evenPage",
        "oddPage",
    ],
    &[
        ("column", 1),
        ("even", 3),
        ("newpage", 2),
        ("next", 2),
        ("odd", 4),
        ("page", 2),
    ],
);

/// Page orientation (`sprmSBOrientation`).
pub(crate) static ORIENTATION: Tokens = Tokens::new("orientation", &["portrait", "landscape"], &[]);

/// Line numbering restart (`sprmSLnc`), OfficeCLI's `lineNumbers` values.
pub(crate) static LINE_NUMBERS: Tokens = Tokens::new(
    "line numbering",
    &["restartPage", "restartSection", "continuous"],
    &[("page", 0), ("section", 1)],
);

/// A section's vertical alignment (`sprmSVjc`).
pub(crate) static SECTION_VALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["top", "center", "both", "bottom"],
    &[],
);

/// Text wrapping around a floating shape (`SPA.wr`).
pub(crate) static SHAPE_WRAP: Tokens = Tokens::new(
    "shape wrap",
    &["topAndBottom", "none", "square", "tight", "through"],
    &[],
);

/// A floating shape's horizontal origin (`SPA.bx`).
pub(crate) static SHAPE_H_RELATIVE: Tokens =
    Tokens::new("horizontal origin", &["margin", "page", "column"], &[]);

/// A floating shape's vertical origin (`SPA.by`).
pub(crate) static SHAPE_V_RELATIVE: Tokens =
    Tokens::new("vertical origin", &["margin", "page", "paragraph"], &[]);

/// Page and paragraph extents, printed as OfficeCLI prints extents.
pub(crate) const EXTENT: LengthSpec = LengthSpec::EXTENT;

const fn raw(name: &'static str, ty: ValueType) -> PropSpec {
    PropSpec {
        name,
        ty,
        access: Access::READ,
        raw: true,
        admission: crate::registry::Admission::NONE,
    }
}

const fn read(name: &'static str, ty: ValueType) -> PropSpec {
    prop(name, ty, Access::READ)
}

/// `/styles`: the number of styles.
pub(crate) const STYLES_PROPS: &[PropSpec] = &[read("count", ValueType::Int)];

mod style;
pub(crate) use style::{STYLE_PARAGRAPH, STYLE_PROPS};

mod numbering;
pub(crate) use numbering::{
    ABSTRACT_NUM_PROPS, LEVEL_JUSTIFICATION, LEVEL_PROPS, NUM_PROPS, NUMBERING_PROPS,
};

/// A `HYPERLINK` field: its instruction switches, then the formatting of
/// its first result run, as DOCX reads a hyperlink's first run.
pub(crate) const HYPERLINK_PROPS: &[PropSpec] = &[
    prop("url", ValueType::Text, READ_SET_ADD),
    prop("anchor", ValueType::Text, READ_ADD),
    prop("tooltip", ValueType::Text, READ_ADD),
    read("tgtFrame", ValueType::Text),
    prop("font", ValueType::Text, READ_ADD),
    prop("size", ValueType::Length(LengthSpec::FONT_SIZE), READ_ADD),
    prop("bold", ValueType::Bool, READ_ADD),
    prop("italic", ValueType::Bool, READ_ADD),
    prop("color", ValueType::Color(ColorContext::Word), READ_ADD),
    prop("underline", ValueType::Token(&UNDERLINE), READ_ADD),
    read("strike", ValueType::Bool),
    prop("rStyle", ValueType::Text, READ_ADD),
    prop("text", ValueType::Text, READ_SET_ADD),
];

/// How an equation object is shown: always inline, as Word shows an
/// `EMBED` field.
pub(crate) static EQUATION_MODE: Tokens = Tokens::new("equation mode", &["inline"], &[]);

/// An equation object: how it is shown, its MTEF converted to LaTeX, and
/// its `Equation Native` stream (the 28-byte header and the MTEF) in
/// base64. `latex`, `omml` or `mtef` writes a new equation's content or
/// replaces an existing one's.
pub(crate) const EQUATION_PROPS: &[PropSpec] = &[
    prop("mode", ValueType::Token(&EQUATION_MODE), Access::READ),
    prop("latex", ValueType::Text, READ_SET_ADD),
    prop("mtef", ValueType::Text, READ_SET_ADD),
    prop("omml", ValueType::Text, SET_ADD_ONLY),
];

/// A bookmark: its name; `text` seeds a new bookmark's covered text.
pub(crate) const BOOKMARK_PROPS: &[PropSpec] = &[
    prop("name", ValueType::Text, READ_SET_ADD),
    prop("text", ValueType::Text, ADD_ONLY),
];

mod field;
pub(crate) use field::{BREAK_PROPS, BREAK_TYPE, FIELD_PROPS, TOC_PROPS};

mod section;
pub(crate) use section::SECTION_PROPS;

/// Paragraph or section direction.
pub(crate) static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);

/// A paragraph tab stop: position in twips, alignment and leader.
pub(crate) const TAB_PROPS: &[PropSpec] = &[
    prop("pos", ValueType::Int, READ_SET_ADD),
    prop("val", ValueType::Token(&TAB_VAL), READ_SET_ADD),
    prop("leader", ValueType::Token(&TAB_LEADER), READ_SET_ADD),
];

/// A main-story text box: its anchor's extent; its story text is the text.
pub(crate) const TEXT_BOX_PROPS: &[PropSpec] = &[
    read("width", ValueType::Length(EXTENT)),
    read("height", ValueType::Length(EXTENT)),
];

/// A floating shape's anchor (`FSPA`): extent, wrapping and origins.
pub(crate) const SHAPE_PROPS: &[PropSpec] = &[
    read("width", ValueType::Length(EXTENT)),
    read("height", ValueType::Length(EXTENT)),
    read("anchor.x", ValueType::Length(SIGNED_POINTS)),
    read("anchor.y", ValueType::Length(SIGNED_POINTS)),
    read("wrap", ValueType::Token(&SHAPE_WRAP)),
    read("hRelative", ValueType::Token(&SHAPE_H_RELATIVE)),
    read("vRelative", ValueType::Token(&SHAPE_V_RELATIVE)),
    read("behindDoc", ValueType::Bool),
];

mod document;
pub(super) use document::DOCUMENT_PROPS;

const DOCUMENT: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Document,
    element: crate::vocab::kind_of("document"),
    aliases: &["document"],
    parents: &[],
    children: &[
        Kind::Body,
        Kind::Header,
        Kind::Footer,
        Kind::Footnote,
        Kind::Endnote,
        Kind::Comments,
        Kind::Styles,
        Kind::Numbering,
        Kind::Bookmark,
        Kind::Field,
        Kind::Toc,
        Kind::Section,
        Kind::FormField,
        Kind::Revision,
        Kind::Watermark,
    ],
    identities: &[],
    paths: &["/"],
    props: DOCUMENT_PROPS,
    gap: None,
};

const BODY: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Body,
    element: crate::vocab::kind_of("body"),
    aliases: &["body"],
    parents: &[Kind::Document],
    children: &[
        Kind::Paragraph,
        Kind::Table,
        Kind::TextBox,
        Kind::Shape,
        Kind::Section,
    ],
    identities: &[],
    paths: &["/body"],
    props: &[],
    gap: None,
};

const PARAGRAPH: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Paragraph,
    element: crate::vocab::kind_of("paragraph"),
    aliases: &["p", "paragraph"],
    parents: &[
        Kind::Body,
        Kind::Cell,
        Kind::Header,
        Kind::Footer,
        Kind::Footnote,
        Kind::Endnote,
        Kind::Comment,
    ],
    children: &[
        Kind::Run,
        Kind::Hyperlink,
        Kind::Tab,
        Kind::Break,
        Kind::Equation,
        Kind::Picture,
        Kind::Ole,
    ],
    identities: &[],
    paths: &[
        "/body/p[N]",
        "/body/tbl[N]/tr[N]/tc[N]/p[N]",
        "/header[N]/p[N]",
        "/footer[N]/p[N]",
        "/footnote[N]/p[N]",
        "/endnote[N]/p[N]",
        "/comments/comment[N]/p[N]",
    ],
    props: PARAGRAPH_PROPS,
    gap: None,
};

const RUN: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Run,
    element: crate::vocab::kind_of("run"),
    aliases: &["r", "run"],
    parents: &[Kind::Paragraph],
    children: &[],
    identities: &[],
    paths: &["/body/p[N]/r[N]"],
    props: RUN_PROPS,
    gap: None,
};

const TABLE: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Table,
    element: crate::vocab::kind_of("table"),
    aliases: &["table", "tbl"],
    parents: &[Kind::Body],
    children: &[Kind::Row, Kind::Column],
    identities: &[],
    paths: &["/body/tbl[N]"],
    props: TABLE_PROPS,
    gap: None,
};

const ROW: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Row,
    element: crate::vocab::kind_of("row"),
    aliases: &["row", "tr"],
    parents: &[Kind::Table],
    children: &[Kind::Cell],
    identities: &[],
    paths: &["/body/tbl[N]/tr[N]"],
    props: ROW_PROPS,
    gap: None,
};

const CELL: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Cell,
    element: crate::vocab::kind_of("cell"),
    aliases: &["cell", "tc"],
    parents: &[Kind::Row],
    children: &[Kind::Paragraph],
    identities: &[],
    paths: &["/body/tbl[N]/tr[N]/tc[N]"],
    props: CELL_PROPS,
    gap: None,
};

const HEADER: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Header,
    element: crate::vocab::kind_of("header"),
    aliases: &["header"],
    parents: &[Kind::Document],
    children: &[Kind::Paragraph, Kind::TextBox],
    identities: &["type"],
    paths: &["/header[N]"],
    props: STORY_PROPS,
    gap: None,
};

const FOOTER: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Footer,
    element: crate::vocab::kind_of("footer"),
    aliases: &["footer"],
    parents: &[Kind::Document],
    children: &[Kind::Paragraph, Kind::TextBox],
    identities: &["type"],
    paths: &["/footer[N]"],
    props: STORY_PROPS,
    gap: None,
};

const FOOTNOTE: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Footnote,
    element: crate::vocab::kind_of("footnote"),
    aliases: &["footnote"],
    parents: &[Kind::Document],
    children: &[Kind::Paragraph],
    identities: &["footnoteId"],
    paths: &["/footnote[N]"],
    props: NOTE_PROPS,
    gap: None,
};

const ENDNOTE: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Endnote,
    element: crate::vocab::kind_of("endnote"),
    aliases: &["endnote"],
    parents: &[Kind::Document],
    children: &[Kind::Paragraph],
    identities: &["endnoteId"],
    paths: &["/endnote[N]"],
    props: NOTE_PROPS,
    gap: None,
};

const COMMENTS: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Comments,
    element: crate::vocab::kind_of("comments"),
    aliases: &["comments"],
    parents: &[Kind::Document],
    children: &[Kind::Comment],
    identities: &[],
    paths: &["/comments"],
    props: &[],
    gap: None,
};

const COMMENT: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Comment,
    element: crate::vocab::kind_of("comment"),
    aliases: &["comment"],
    parents: &[Kind::Comments],
    children: &[Kind::Paragraph],
    identities: &["commentId"],
    paths: &["/comments/comment[N]"],
    props: COMMENT_PROPS,
    gap: None,
};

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

const STYLES: ElementSpec<Kind> = element(
    Kind::Styles,
    "styles",
    &["styles"],
    &[Kind::Document],
    &[Kind::Style],
    &[],
    &["/styles"],
    STYLES_PROPS,
);

const STYLE: ElementSpec<Kind> = element(
    Kind::Style,
    "style",
    &["style"],
    &[Kind::Styles],
    &[],
    &[],
    &["/styles/<id or name>"],
    STYLE_PROPS,
);

const NUMBERING: ElementSpec<Kind> = element(
    Kind::Numbering,
    "numbering",
    &["numbering"],
    &[Kind::Document],
    &[Kind::AbstractNum, Kind::Num],
    &[],
    &["/numbering"],
    NUMBERING_PROPS,
);

const ABSTRACT_NUM: ElementSpec<Kind> = element(
    Kind::AbstractNum,
    "abstractNum",
    &["abstractnum"],
    &[Kind::Numbering],
    &[Kind::Level],
    &["id"],
    &["/numbering/abstractNum[N]"],
    ABSTRACT_NUM_PROPS,
);

const NUM: ElementSpec<Kind> = element(
    Kind::Num,
    "num",
    &["num"],
    &[Kind::Numbering],
    &[],
    &["id"],
    &["/numbering/num[N]"],
    NUM_PROPS,
);

const LEVEL: ElementSpec<Kind> = element(
    Kind::Level,
    "level",
    &["level", "lvl"],
    &[Kind::AbstractNum],
    &[],
    &["ilvl"],
    &["/numbering/abstractNum[N]/level[L]"],
    LEVEL_PROPS,
);

const HYPERLINK: ElementSpec<Kind> = element(
    Kind::Hyperlink,
    "hyperlink",
    &["hyperlink"],
    &[Kind::Paragraph],
    &[],
    &[],
    &["/body/p[N]/hyperlink[M]"],
    HYPERLINK_PROPS,
);

pub(crate) const PICTURE_PROPS: &[PropSpec] = &[
    prop("width", ValueType::Length(LengthSpec::EXTENT), READ_SET_ADD),
    prop(
        "height",
        ValueType::Length(LengthSpec::EXTENT),
        READ_SET_ADD,
    ),
    prop("alt", ValueType::Text, READ_SET_ADD),
    read("format", ValueType::Text),
    read("floating", ValueType::Bool),
    read("start", ValueType::Int),
    prop("src", ValueType::Text, SET_ADD_ONLY),
    read("progId", ValueType::Text),
    prop("crop", ValueType::Text, READ_SET_ADD),
    prop("cropLeft", ValueType::Text, SET_ADD_ONLY),
    prop("cropTop", ValueType::Text, SET_ADD_ONLY),
    prop("cropRight", ValueType::Text, SET_ADD_ONLY),
    prop("cropBottom", ValueType::Text, SET_ADD_ONLY),
];
pub(crate) const FORM_PROPS: &[PropSpec] = &[
    read("type", ValueType::Text),
    read("name", ValueType::Text),
    read("value", ValueType::Text),
    read("checked", ValueType::Bool),
    read("start", ValueType::Int),
    read("end", ValueType::Int),
    read("text", ValueType::Text),
    read("hasFormFieldData", ValueType::Bool),
];
pub(crate) const REVISION_PROPS: &[PropSpec] = &[
    read("type", ValueType::Text),
    read("author", ValueType::Text),
    read("date", ValueType::Text),
    read("start", ValueType::Int),
    read("end", ValueType::Int),
    read("id", ValueType::Int),
    prop("action", ValueType::Token(&REVISION_ACTION), SET_ONLY),
    read("text", ValueType::Text),
];
pub(super) static REVISION_ACTION: Tokens =
    Tokens::new("revision action", &["accept", "reject"], &[]);
const PICTURE: ElementSpec<Kind> = element(
    Kind::Picture,
    "picture",
    &["image", "img", "picture"],
    &[Kind::Paragraph],
    &[],
    &[],
    &["/body/p[N]/picture[M]"],
    PICTURE_PROPS,
);
const FORM_FIELD: ElementSpec<Kind> = element(
    Kind::FormField,
    "formfield",
    &["formfield"],
    &[Kind::Document],
    &[],
    &["name"],
    &["/formfield[N]", "/formfield[@name=X]"],
    FORM_PROPS,
);
const REVISION: ElementSpec<Kind> = element(
    Kind::Revision,
    "revision",
    &["revision"],
    &[Kind::Document],
    &[],
    &["id", "type"],
    &["/revision[N]", "/revision", "/revision[@type=X]"],
    REVISION_PROPS,
);

const EQUATION: ElementSpec<Kind> = element(
    Kind::Equation,
    "equation",
    &["equation", "math", "omath"],
    &[Kind::Paragraph],
    &[],
    &[],
    &["/body/p[N]/equation[M]"],
    &crate::format::equation::projection::<{ EQUATION_PROPS.len() }>(
        litchi_core::FileFormat::Doc,
        EQUATION_PROPS,
    ),
);

const BOOKMARK: ElementSpec<Kind> = element(
    Kind::Bookmark,
    "bookmark",
    &["bookmark"],
    &[Kind::Document],
    &[],
    &["name"],
    &["/bookmark[N]", "/bookmark[@name=X]"],
    BOOKMARK_PROPS,
);

const FIELD: ElementSpec<Kind> = element(
    Kind::Field,
    "field",
    &["field"],
    &[Kind::Document],
    &[],
    &[],
    &["/field[N]"],
    FIELD_PROPS,
);

const TOC: ElementSpec<Kind> = element(
    Kind::Toc,
    "toc",
    &["tableofcontents", "toc"],
    &[Kind::Document],
    &[],
    &[],
    &["/toc[N]"],
    TOC_PROPS,
);

const SECTION: ElementSpec<Kind> = element(
    Kind::Section,
    "section",
    &["section", "sectionbreak", "sectpr"],
    &[Kind::Document, Kind::Body],
    &[],
    &[],
    &["/section[N]", "/body/section[N]"],
    SECTION_PROPS,
);

const TAB: ElementSpec<Kind> = element(
    Kind::Tab,
    "tab",
    &["tab"],
    &[Kind::Paragraph],
    &[],
    &[],
    &["/body/p[N]/tab[M]"],
    TAB_PROPS,
);

const BREAK: ElementSpec<Kind> = element(
    Kind::Break,
    "break",
    &["br", "break", "pagebreak"],
    &[Kind::Paragraph],
    &[],
    &[],
    &["/body/p[N]/break[M]"],
    BREAK_PROPS,
);

const TEXT_BOX: ElementSpec<Kind> = element(
    Kind::TextBox,
    "textbox",
    &["textbox"],
    &[Kind::Body, Kind::Header, Kind::Footer],
    &[Kind::Ole],
    &[],
    &[
        "/body/textbox[N]",
        "/header[N]/textbox[M]",
        "/footer[N]/textbox[M]",
    ],
    TEXT_BOX_PROPS,
);

const SHAPE: ElementSpec<Kind> = element(
    Kind::Shape,
    "shape",
    &["shape"],
    &[Kind::Body],
    &[],
    &[],
    &["/body/shape[N]"],
    SHAPE_PROPS,
);

/// The one static table shared by path resolution, query compilation and the
/// node-view projection.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: Kind::Document,
    elements: &[
        DOCUMENT,
        BODY,
        PARAGRAPH,
        RUN,
        TABLE,
        ROW,
        CELL,
        HEADER,
        FOOTER,
        FOOTNOTE,
        ENDNOTE,
        COMMENTS,
        COMMENT,
        STYLES,
        STYLE,
        NUMBERING,
        ABSTRACT_NUM,
        NUM,
        LEVEL,
        HYPERLINK,
        BOOKMARK,
        FIELD,
        TOC,
        SECTION,
        TAB,
        BREAK,
        TEXT_BOX,
        SHAPE,
        EQUATION,
        PICTURE,
        element(
            Kind::Ole,
            "ole",
            &["embed", "object", "ole", "oleobject"],
            &[Kind::Paragraph, Kind::TextBox],
            &[Kind::Chart],
            &[],
            &[
                "/body/p[N]/ole[M]",
                "/body/tbl[N]/tr[M]/tc[K]/p[L]/ole[J]",
                "/header[N]/p[M]/ole[K]",
                "/footer[N]/p[M]/ole[K]",
                "/footnote[N]/p[M]/ole[K]",
                "/endnote[N]/p[M]/ole[K]",
                "/comments/comment[N]/p[M]/ole[K]",
                "/body/textbox[N]/ole[M]",
                "/header[N]/textbox[M]/ole[K]",
                "/footer[N]/textbox[M]/ole[K]",
            ],
            super::ole::PROPS,
        ),
        REVISION,
        FORM_FIELD,
        table::COLUMN,
        watermark::ELEMENT,
        chart::CHART,
        chart::SERIES,
        chart::AXIS,
    ],
    // Concepts the native `litchi-doc` reader models but the unified adapter
    // does not yet project, under their OfficeCLI DOCX type names.
    gaps: &[
        // Equation objects are `equation` nodes; the legacy `EQ` field
        // equations are not.
        GapSpec {
            subject: Subject::PropertyWire {
                element: "equation",
                key: "eqField",
            },
            code: crate::Code::UnsupportedCapability,
            follow_up: "DOC EQ fields as `equation` nodes",
            reason: "legacy EQ field equations are read as fields, not projected as equation nodes",
        },
        GapSpec {
            subject: Subject::ElementWire("sdt"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: content controls are DOCX-only",
            reason: "Word 97-2003 binary documents have no structured document tags",
        },
        // OfficeCLI elements the DOC adapter has no kind for.
        word_family_gap(
            "bookmarkEnd",
            "not supported yet",
            "a bookmark is one node over its start and end; a standalone end marker is not addressed on its own",
        ),
        word_family_gap(
            "permStart",
            "not supported yet",
            "DOC editing-permission ranges are not projected as nodes",
        ),
        word_family_gap(
            "ptab",
            "not supported yet",
            "positional tabs are not projected as nodes",
        ),
        word_family_gap(
            "fieldChar",
            "none: out of scope",
            "a complex field is one field node; its field-character and instruction parts are not separate elements",
        ),
        word_family_gap(
            "instrText",
            "none: out of scope",
            "a complex field is one field node; its field-character and instruction parts are not separate elements",
        ),
        GapSpec {
            subject: Subject::ElementWire("diagram"),
            code: crate::Code::UnsupportedPath,
            follow_up: "none: out of scope",
            reason: "OfficeCLI's diagram renders Mermaid text into shapes or a picture; rendering is outside the unified API",
        },
    ],
};

check_format_spec!(SPEC);

const _: () = assert!(
    SPEC.elements.len() <= 128,
    "a query kind set holds 128 kinds"
);

/// Elements the unified DOC writer sets (including hyperlinks,
/// bookmarks, tab stops and sections).
pub(crate) const SETTABLE: &[&str] = &[
    "watermark",
    "comment",
    "footnote",
    "endnote",
    "toc",
    "field",
    "header",
    "footer",
    "abstractNum",
    "level",
    "num",
    "style",
    "document",
    "tbl",
    "tr",
    "tc",
    "picture",
    "revision",
    "p",
    "r",
    "hyperlink",
    "bookmark",
    "tab",
    "section",
    #[cfg(feature = "equation")]
    "equation",
    "break",
];
/// Elements the unified DOC writer creates.
pub(crate) const ADDABLE: &[&str] = &[
    "watermark",
    "picture",
    "comment",
    "tbl",
    "tr",
    "tc",
    "col",
    "section",
    "footnote",
    "endnote",
    "toc",
    "field",
    "header",
    "footer",
    "abstractNum",
    "level",
    "num",
    "style",
    "p",
    "r",
    "hyperlink",
    "bookmark",
    "tab",
    #[cfg(feature = "equation")]
    "equation",
    "break",
];
/// Elements the unified DOC writer removes.
pub(crate) const REMOVABLE: &[&str] = &[
    "watermark",
    "ole",
    "picture",
    "comment",
    "comments",
    "abstractNum",
    "num",
    "tbl",
    "tr",
    "tc",
    "col",
    "section",
    "footnote",
    "endnote",
    "toc",
    "field",
    "header",
    "footer",
    "style",
    "p",
    "r",
    "hyperlink",
    "bookmark",
    "tab",
    "equation",
    "break",
];

/// A gap for an OfficeCLI Word element the table has no kind for:
/// naming it is `unsupported_capability`.
const fn word_family_gap(
    element: &'static str,
    follow_up: &'static str,
    reason: &'static str,
) -> GapSpec {
    GapSpec {
        subject: Subject::ElementWire(element),
        code: crate::Code::UnsupportedCapability,
        follow_up,
        reason,
    }
}

pub(super) mod chart;
mod watermark;
pub(super) use watermark::PROPS as WATERMARK_PROPS;

pub(crate) const fn alignment_name(
    justification: litchi_doc::parts::pap::Justification,
) -> &'static str {
    use litchi_doc::parts::pap::Justification as J;
    match justification {
        J::Left => "left",
        J::Center => "center",
        J::Right => "right",
        J::Justified => "justify",
        J::Distributed => "distribute",
        J::MediumKashida => "mediumKashida",
        J::Indented => "indented",
        J::HighKashida => "highKashida",
        J::LowKashida => "lowKashida",
        J::ThaiDistributed => "thaiDistribute",
    }
}

mod run;
pub(crate) use run::{run_effect_key, underline_name, underline_style};
