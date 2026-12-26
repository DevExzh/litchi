//! The source-backed RTF vocabulary exposed by the unified adapter: the main
//! story's paragraphs, runs, hyperlinks, pictures and tables, the
//! header/footer, note and comment stories, the stylesheet and the list
//! tables.

use crate::node::spec::{
    Access, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::value::{ColorContext, LengthContext, LengthSpec, LengthStyle, Tokens, ValueType};

/// A RTF node kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Kind {
    /// The document root (`/`).
    Document,
    /// The main story (`/body`).
    Body,
    /// An ordinary main-story paragraph (`/body/p[N]`) or a header/footer
    /// paragraph (`/header[N]/p[M]`).
    Paragraph,
    /// A contiguous character-format run (`/body/p[N]/r[N]`).
    Run,
    /// A top-level body table (`/body/tbl[N]`).
    Table,
    /// A table row (`/body/tbl[N]/tr[M]`).
    Row,
    /// A table cell (`/body/tbl[N]/tr[M]/tc[K]`).
    Cell,
    /// A header story (`/header[N]`).
    Header,
    /// A footer story (`/footer[N]`).
    Footer,
    /// A footnote (`/footnote[N]`, the Nth footnote in source order).
    Footnote,
    /// An endnote (`/endnote[N]`, the Nth endnote in source order).
    Endnote,
    /// The comment collection (`/comments`).
    Comments,
    /// A comment (`/comments/comment[N]`).
    Comment,
    /// A main-story `HYPERLINK` field (`/body/p[N]/hyperlink[M]`).
    Hyperlink,
    /// A main-story picture (`/body/p[N]/picture[M]`).
    Picture,
    /// The stylesheet (`/styles`).
    Styles,
    /// A stylesheet entry (`/styles/<name>`).
    Style,
    /// The list tables (`/numbering`).
    Numbering,
    /// A list definition (`/numbering/abstractNum[N]`).
    AbstractNum,
    /// A list override (`/numbering/num[N]`).
    Num,
    /// A list level (`/numbering/abstractNum[N]/level[L]`).
    Level,
    /// A section (`/section[N]`).
    Section,
    /// A main-story bookmark (`/bookmark[N]`, `/bookmark[@name=X]`).
    Bookmark,
    /// A main-story field (`/field[N]`).
    Field,
    /// A main-story `TOC` field (`/toc[N]`).
    Toc,
    /// A main-story paragraph's tab stop (`/body/p[N]/tab[M]`).
    Tab,
    /// A main-story text box (`/body/textbox[N]`).
    TextBox,
    /// A main-story drawing shape (`/body/shape[N]`).
    Shape,
    /// An explicit break in a body paragraph.
    Break,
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
            Self::Cell => "cell",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
            Self::Comments => "comments",
            Self::Comment => "comment",
            Self::Hyperlink => "hyperlink",
            Self::Picture => "picture",
            Self::Styles => "styles",
            Self::Style => "style",
            Self::Numbering => "numbering",
            Self::AbstractNum => "abstractNum",
            Self::Num => "num",
            Self::Level => "level",
            Self::Section => "section",
            Self::Bookmark => "bookmark",
            Self::Field => "field",
            Self::Toc => "toc",
            Self::Tab => "tab",
            Self::TextBox => "textbox",
            Self::Shape => "shape",
            Self::Break => "break",
        }
    }
}

impl ElementKind for Kind {
    const VOCABULARY: &'static Vocabulary = &vocabulary::RTF;
    const ROOT: Self = Self::Document;

    fn from_name(name: &str) -> Option<Self> {
        match name {
            "document" => Some(Self::Document),
            "body" => Some(Self::Body),
            "p" | "paragraph" => Some(Self::Paragraph),
            "r" | "run" => Some(Self::Run),
            "tbl" | "table" => Some(Self::Table),
            "tr" | "row" => Some(Self::Row),
            "tc" | "cell" => Some(Self::Cell),
            "header" => Some(Self::Header),
            "footer" => Some(Self::Footer),
            "footnote" => Some(Self::Footnote),
            "endnote" => Some(Self::Endnote),
            "comments" => Some(Self::Comments),
            "comment" => Some(Self::Comment),
            "hyperlink" => Some(Self::Hyperlink),
            "picture" => Some(Self::Picture),
            "styles" => Some(Self::Styles),
            "style" => Some(Self::Style),
            "numbering" => Some(Self::Numbering),
            "abstractNum" => Some(Self::AbstractNum),
            "num" => Some(Self::Num),
            "level" => Some(Self::Level),
            "section" => Some(Self::Section),
            "bookmark" => Some(Self::Bookmark),
            "field" => Some(Self::Field),
            "toc" => Some(Self::Toc),
            "tab" => Some(Self::Tab),
            "textbox" => Some(Self::TextBox),
            "shape" => Some(Self::Shape),
            "break" | "br" | "pagebreak" => Some(Self::Break),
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
            Self::Cell => "tc",
            Self::Header => "header",
            Self::Footer => "footer",
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
            Self::Comments => "comments",
            Self::Comment => "comment",
            Self::Hyperlink => "hyperlink",
            Self::Picture => "picture",
            Self::Styles => "styles",
            Self::Style => "style",
            Self::Numbering => "numbering",
            Self::AbstractNum => "abstractNum",
            Self::Num => "num",
            Self::Level => "level",
            Self::Section => "section",
            Self::Bookmark => "bookmark",
            Self::Field => "field",
            Self::Toc => "toc",
            Self::Tab => "tab",
            Self::TextBox => "textbox",
            Self::Shape => "shape",
            Self::Break => "break",
        }
    }

    fn ordinal(self) -> u8 {
        self as u8
    }
}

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
        Kind::Section,
        Kind::Bookmark,
        Kind::Field,
        Kind::Toc,
    ],
    identities: &[],
    paths: &["/"],
    props: &[],
    gap: None,
};

const BODY: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Body,
    element: crate::vocab::kind_of("body"),
    aliases: &["body"],
    parents: &[Kind::Document],
    children: &[Kind::Paragraph, Kind::Table, Kind::TextBox, Kind::Shape],
    identities: &[],
    paths: &["/body"],
    props: &[],
    gap: None,
};

pub(crate) static ALIGNMENT: Tokens =
    Tokens::new("alignment", &["left", "right", "center", "justify"], &[]);

/// The complete local underline vocabulary retained by the native RTF
/// formatter.  Every native variant has its own token so a read never
/// collapses a dotted, dashed, or wave underline into the generic `single`
/// value used by some other document families.
pub(crate) static RUN_UNDERLINE: Tokens = Tokens::new(
    "underline",
    &[
        "none",
        "single",
        "double",
        "dotted",
        "dashed",
        "dashDot",
        "dashDotDot",
        "words",
        "thick",
        "wave",
        "hairline",
        "thickDotted",
        "thickDashed",
        "thickDashDot",
        "thickDashDotDot",
        "thickLongDash",
        "longDash",
        "heavyWave",
        "doubleWave",
    ],
    &[],
);

/// Nonnegative paragraph spacing, read as Word twips and printed in points.
pub(crate) const SPACING: LengthSpec =
    LengthSpec::new(LengthContext::WordSpacing, LengthStyle::Points);

/// Signed paragraph offsets, read with the ordinary signed length coercion
/// and printed in points.
pub(crate) const SIGNED_POINTS: LengthSpec =
    LengthSpec::new(LengthContext::Emu, LengthStyle::Points);

pub(crate) static SCRIPT: Tokens = Tokens::new(
    "vertAlign",
    &["baseline", "superscript", "subscript"],
    &[("sub", 2), ("super", 1)],
);

static LINE_RULE: Tokens = Tokens::new(
    "line rule",
    &["auto", "exact", "atLeast"],
    &[("multiple", 0)],
);

const READ_ADD: Access = Access {
    get: true,
    set: false,
    add: true,
};
const SET_ADD: Access = Access {
    get: false,
    set: true,
    add: true,
};
const ADD_ONLY: Access = Access {
    get: false,
    set: false,
    add: true,
};

const fn paragraph_property(name: &'static str, ty: ValueType) -> PropSpec {
    let mut p = prop(name, ty, READ_SET_ADD);
    p.admission.clear = true;
    p
}

// Run and style properties have the same script indices. On a paragraph
// these properties apply to the initial text only.
macro_rules! with_scripts {
    ($access:expr; $($base:expr,)*) => {&[
        $($base,)*
        prop("font.latin", ValueType::Text, $access),
        prop("font.ascii", ValueType::Text, $access),
        prop("font.hAnsi", ValueType::Text, $access),
        prop("font.ea", ValueType::Text, $access),
        prop("font.cs", ValueType::Text, $access),
        prop("size.cs", ValueType::Length(LengthSpec::FONT_SIZE), $access),
        prop("bold.cs", ValueType::Bool, $access),
        prop("italic.cs", ValueType::Bool, $access),
        prop("kern", ValueType::Int, $access),
        prop("lang.latin", ValueType::Text, $access),
        prop("lang.ea", ValueType::Text, $access),
        prop("lang.cs", ValueType::Text, $access),
        prop("font.asciiTheme", ValueType::Token(&super::scripts::THEME), $access),
        prop("font.hAnsiTheme", ValueType::Token(&super::scripts::THEME), $access),
        prop("font.eaTheme", ValueType::Token(&super::scripts::THEME), $access),
        prop("font.csTheme", ValueType::Token(&super::scripts::THEME), $access),
    ]};
}

pub(crate) static PARAGRAPH_PROPS: &[PropSpec] = with_scripts!(ADD_ONLY;
    PropSpec {
        name: "text",
        ty: ValueType::Text,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "align",
        ty: ValueType::Token(&ALIGNMENT),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "spaceBefore",
        ty: ValueType::Length(SPACING),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "spaceAfter",
        ty: ValueType::Length(SPACING),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "indent",
        ty: ValueType::Length(SIGNED_POINTS),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "rightIndent",
        ty: ValueType::Length(SIGNED_POINTS),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "firstLineIndent",
        ty: ValueType::Length(SIGNED_POINTS),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "keepNext",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "keepLines",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "pageBreakBefore",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    paragraph_property("style", ValueType::Text),
    prop("numId", ValueType::Int, Access::READ),
    prop("numLevel", ValueType::Int, Access::READ),
    prop("outlineLvl", ValueType::Int, READ_SET_ADD),
    prop("widowControl", ValueType::Bool, READ_SET_ADD),
    prop(
        "hangingIndent",
        ValueType::Length(SIGNED_POINTS),
        READ_SET_ADD,
    ),
    prop("spaceBeforeAuto", ValueType::Bool, READ_SET_ADD),
    prop("spaceAfterAuto", ValueType::Bool, READ_SET_ADD),
    prop("contextualSpacing", ValueType::Bool, READ_SET_ADD),
    paragraph_property("shd", ValueType::Text),
    paragraph_property("fill", ValueType::Color(ColorContext::Word)),
    paragraph_property("border.top", ValueType::Text),
    paragraph_property("border.left", ValueType::Text),
    paragraph_property("border.bottom", ValueType::Text),
    paragraph_property("border.right", ValueType::Text),
    paragraph_property("border.between", ValueType::Text),
    paragraph_property("border.bar", ValueType::Text),
    paragraph_property("tabs", ValueType::List),
    paragraph_property("direction", ValueType::Token(&DIRECTION)),
    paragraph_property("lineSpacing", ValueType::Text),
    paragraph_property("lineRule", ValueType::Token(&LINE_RULE)),
    // Character properties apply to the initial run of an added paragraph.
    prop("font", ValueType::Text, ADD_ONLY),
    prop("color", ValueType::Color(ColorContext::Word), ADD_ONLY),
    prop("highlight", ValueType::Color(ColorContext::Word), ADD_ONLY),
    prop("bold", ValueType::Bool, ADD_ONLY),
    prop("italic", ValueType::Bool, ADD_ONLY),
    prop("size", ValueType::Length(LengthSpec::FONT_SIZE), ADD_ONLY),
    prop("underline", ValueType::Token(&RUN_UNDERLINE), ADD_ONLY),
    prop("strike", ValueType::Bool, ADD_ONLY),
    prop("dstrike", ValueType::Bool, ADD_ONLY),
    prop("vanish", ValueType::Bool, ADD_ONLY),
    prop("caps", ValueType::Bool, ADD_ONLY),
    prop("smallcaps", ValueType::Bool, ADD_ONLY),
    prop("outline", ValueType::Bool, ADD_ONLY),
    prop("superscript", ValueType::Bool, ADD_ONLY),
    prop("subscript", ValueType::Bool, ADD_ONLY),
    prop("vertAlign", ValueType::Token(&SCRIPT), ADD_ONLY),
    prop("charSpacing", ValueType::Length(SIGNED_POINTS), ADD_ONLY),
    prop(
        "underline.color",
        ValueType::Color(ColorContext::Word),
        ADD_ONLY,
    ),
    prop("shadow", ValueType::Bool, ADD_ONLY),
    prop("emboss", ValueType::Bool, ADD_ONLY),
    prop("imprint", ValueType::Bool, ADD_ONLY),
    prop("noproof", ValueType::Bool, ADD_ONLY),
);

/// Local character properties for a native RTF run.  The scalar types follow
/// the common word-processing run registry, while the native RTF projection
/// keeps its own exact underline token vocabulary.  The format facets are
/// writable through the native run patch with source-bound fonts and colors.
pub(crate) static RUN_PROPS: &[PropSpec] = with_scripts!(READ_SET_ADD;
    PropSpec {
        name: "text",
        ty: ValueType::Text,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "font",
        ty: ValueType::Text,
        access: READ_SET_ADD,
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "size",
        ty: ValueType::Length(LengthSpec::FONT_SIZE),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "bold",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "italic",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "color",
        ty: ValueType::Color(ColorContext::Word),
        access: READ_SET_ADD,
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "underline",
        ty: ValueType::Token(&RUN_UNDERLINE),
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "strike",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "dstrike",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "vanish",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "caps",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "smallcaps",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    PropSpec {
        name: "outline",
        ty: ValueType::Bool,
        access: Access {
            get: true,
            set: true,
            add: true,
        },
        raw: false,
        admission: crate::registry::Admission::NONE,
    },
    prop("rStyle", ValueType::Text, Access::READ),
    prop("superscript", ValueType::Bool, READ_SET_ADD),
    prop("subscript", ValueType::Bool, READ_SET_ADD),
    prop("vertAlign", ValueType::Token(&SCRIPT), READ_SET_ADD),
    prop(
        "charSpacing",
        ValueType::Length(SIGNED_POINTS),
        READ_SET_ADD,
    ),
    prop(
        "highlight",
        ValueType::Color(ColorContext::Word),
        READ_SET_ADD,
    ),
    prop(
        "underline.color",
        ValueType::Color(ColorContext::Word),
        READ_SET_ADD,
    ),
    prop("fill", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("shadow", ValueType::Bool, READ_SET_ADD),
    prop("emboss", ValueType::Bool, READ_SET_ADD),
    prop("imprint", ValueType::Bool, READ_SET_ADD),
    prop("noproof", ValueType::Bool, READ_SET_ADD),
    prop("rtl", ValueType::Bool, READ_SET_ADD),
);

pub(crate) const fn alignment_name(alignment: litchi_rtf::Alignment) -> &'static str {
    match alignment {
        litchi_rtf::Alignment::Left => "left",
        litchi_rtf::Alignment::Right => "right",
        litchi_rtf::Alignment::Center => "center",
        litchi_rtf::Alignment::Justify => "justify",
    }
}

pub(crate) const fn underline_name(underline: litchi_rtf::text::Underline) -> &'static str {
    match underline {
        litchi_rtf::text::Underline::None => "none",
        litchi_rtf::text::Underline::Single => "single",
        litchi_rtf::text::Underline::Double => "double",
        litchi_rtf::text::Underline::Dotted => "dotted",
        litchi_rtf::text::Underline::Dashed => "dashed",
        litchi_rtf::text::Underline::DashDot => "dashDot",
        litchi_rtf::text::Underline::DashDotDot => "dashDotDot",
        litchi_rtf::text::Underline::Words => "words",
        litchi_rtf::text::Underline::Thick => "thick",
        litchi_rtf::text::Underline::Wave => "wave",
        litchi_rtf::text::Underline::Hairline => "hairline",
        litchi_rtf::text::Underline::ThickDotted => "thickDotted",
        litchi_rtf::text::Underline::ThickDashed => "thickDashed",
        litchi_rtf::text::Underline::ThickDashDot => "thickDashDot",
        litchi_rtf::text::Underline::ThickDashDotDot => "thickDashDotDot",
        litchi_rtf::text::Underline::ThickLongDash => "thickLongDash",
        litchi_rtf::text::Underline::LongDash => "longDash",
        litchi_rtf::text::Underline::HeavyWave => "heavyWave",
        litchi_rtf::text::Underline::DoubleWave => "doubleWave",
    }
}

const fn prop(name: &'static str, ty: ValueType, access: Access) -> PropSpec {
    PropSpec {
        name,
        ty,
        access,
        raw: false,
        admission: crate::registry::Admission::NONE,
    }
}

const READ_SET: Access = Access {
    get: true,
    set: true,
    add: false,
};

/// Header/footer kinds: `default` for every page, `first`, `even` (left) and
/// `odd` (right) pages.
pub(crate) static STORY_TYPE: Tokens =
    Tokens::new("type", &["default", "first", "even", "odd"], &[]);

/// Native table-cell vertical alignment.
pub(crate) static VALIGN: Tokens = Tokens::new("valign", &["top", "center", "bottom"], &[]);

/// Native cell merge roles.
pub(crate) static MERGE: Tokens = Tokens::new("merge", &["restart", "continue"], &[]);

/// Native picture formats.
pub(crate) static PICTURE_TYPE: Tokens = Tokens::new(
    "type",
    &[
        "png", "jpeg", "emf", "wmf", "pict", "bmp", "dib", "gif", "tiff", "unknown",
    ],
    &[],
);

/// Stylesheet entry kinds.
pub(crate) static STYLE_TYPE: Tokens =
    Tokens::new("type", &["paragraph", "character", "section", "table"], &[]);

/// List-level number formats, under the OOXML `ST_NumberFormat` spelling.
pub(crate) static NUMBER_FORMAT: Tokens = Tokens::new(
    "numFmt",
    &[
        "decimal",
        "upperRoman",
        "lowerRoman",
        "upperLetter",
        "lowerLetter",
        "ordinal",
        "cardinalText",
        "ordinalText",
        "bullet",
        "none",
        "other",
    ],
    &[],
);

const SET_ONLY: Access = Access {
    get: false,
    set: true,
    add: false,
};
static TABLE_ALIGN: Tokens = Tokens::new("align", &["left", "center", "right"], &[]);
pub(super) static CELL_FLOW: Tokens = Tokens::new(
    "textDirection",
    &["lrTb", "tbRl", "btLr", "lrTbV", "tbRlV"],
    &[],
);

/// Table properties, in node property-table order.
pub(crate) static TABLE_PROPS: &[PropSpec] = &[
    prop("rows", ValueType::Int, READ_ADD),
    prop("cols", ValueType::Int, READ_ADD),
    prop("align", ValueType::Token(&TABLE_ALIGN), READ_SET),
    prop("indent", ValueType::Int, READ_SET),
    prop("width", ValueType::Length(SPACING), READ_SET),
    prop("colWidths", ValueType::Text, SET_ADD),
    prop("cellSpacing", ValueType::Int, READ_SET),
    prop("padding", ValueType::Int, SET_ONLY),
    prop("border.all", ValueType::Text, SET_ADD),
    prop("border.top", ValueType::Text, SET_ADD),
    prop("border.bottom", ValueType::Text, SET_ADD),
    prop("border.left", ValueType::Text, SET_ADD),
    prop("border.right", ValueType::Text, SET_ADD),
    prop("border.horizontal", ValueType::Text, SET_ADD),
    prop("border.vertical", ValueType::Text, SET_ADD),
    prop("data", ValueType::Text, ADD_ONLY),
];

static HEIGHT_RULE: Tokens = Tokens::new("height rule", &["auto", "exact", "atLeast"], &[]);

/// Row properties, in node property-table order.
pub(crate) static ROW_PROPS: &[PropSpec] = &[
    prop("header", ValueType::Bool, READ_SET),
    prop("cantSplit", ValueType::Bool, READ_SET),
    prop("height", ValueType::Length(SPACING), READ_SET),
    prop("height.exact", ValueType::Length(SPACING), SET_ONLY),
    prop("cellSpacing", ValueType::Int, READ_SET),
    prop("height.rule", ValueType::Token(&HEIGHT_RULE), Access::READ),
    prop("cols", ValueType::Int, ADD_ONLY),
];

/// Cell properties, in node property-table order.
pub(crate) static CELL_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("width", ValueType::Length(SIGNED_POINTS), READ_SET_ADD),
    prop("valign", ValueType::Token(&VALIGN), READ_SET),
    prop("vmerge", ValueType::Token(&MERGE), Access::READ),
    prop("hmerge", ValueType::Token(&MERGE), Access::READ),
    prop("fill", ValueType::Color(ColorContext::Word), READ_SET),
    prop("nowrap", ValueType::Bool, READ_SET),
    prop("fitText", ValueType::Bool, READ_SET),
    prop("tcFitText", ValueType::Bool, READ_SET),
    prop("hideMark", ValueType::Bool, READ_SET),
    prop("textDirection", ValueType::Token(&CELL_FLOW), READ_SET),
    prop("padding.top", ValueType::Int, READ_SET),
    prop("padding.bottom", ValueType::Int, READ_SET),
    prop("padding.left", ValueType::Int, READ_SET),
    prop("padding.right", ValueType::Int, READ_SET),
    prop("border.all", ValueType::Text, SET_ONLY),
    prop("border.top", ValueType::Text, SET_ONLY),
    prop("border.bottom", ValueType::Text, SET_ONLY),
    prop("border.left", ValueType::Text, SET_ONLY),
    prop("border.right", ValueType::Text, SET_ONLY),
    prop("border.tl2br", ValueType::Text, SET_ONLY),
    prop("border.tr2bl", ValueType::Text, SET_ONLY),
];

/// Header and footer story properties.
pub(crate) static STORY_PROPS: &[PropSpec] = &[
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
    prop("underline", ValueType::Token(&RUN_UNDERLINE), READ_SET_ADD),
    prop("align", ValueType::Token(&ALIGNMENT), READ_SET_ADD),
    prop("direction", ValueType::Token(&DIRECTION), SET_ADD),
    prop(
        "field",
        ValueType::Token(&crate::format::field_code::STORY_FIELD),
        ADD_ONLY,
    ),
];

/// Footnote and endnote properties.
pub(crate) static NOTE_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("number", ValueType::Int, Access::READ),
    prop("font", ValueType::Text, READ_SET_ADD),
    prop(
        "size",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET_ADD,
    ),
    prop("bold", ValueType::Bool, READ_SET_ADD),
    prop("italic", ValueType::Bool, READ_SET_ADD),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("underline", ValueType::Token(&RUN_UNDERLINE), READ_SET_ADD),
    prop("align", ValueType::Token(&ALIGNMENT), SET_ADD),
    prop("direction", ValueType::Token(&DIRECTION), SET_ADD),
    prop("font.latin", ValueType::Text, SET_ADD),
    prop("font.ea", ValueType::Text, SET_ADD),
    prop("font.cs", ValueType::Text, SET_ADD),
    prop("size.cs", ValueType::Length(LengthSpec::FONT_SIZE), SET_ADD),
    prop("bold.cs", ValueType::Bool, SET_ADD),
    prop("italic.cs", ValueType::Bool, SET_ADD),
];

/// Comment properties.
pub(crate) const COMMENT_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET),
    prop("author", ValueType::Text, Access::READ),
    prop("initials", ValueType::Text, Access::READ),
    prop("date", ValueType::Text, Access::READ),
];

/// Main-story `HYPERLINK` field properties; the cached result is the text.
pub(crate) static HYPERLINK_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_ADD),
    prop("url", ValueType::Text, READ_ADD),
    prop("anchor", ValueType::Text, READ_ADD),
    prop("tooltip", ValueType::Text, READ_ADD),
    prop("tgtFrame", ValueType::Text, Access::READ),
];

/// Inline pictures and their Word compatibility copies.
pub(crate) static PICTURE_PROPS: &[PropSpec] = &[
    prop("width", ValueType::Length(LengthSpec::EXTENT), READ_SET_ADD),
    prop(
        "height",
        ValueType::Length(LengthSpec::EXTENT),
        READ_SET_ADD,
    ),
    prop("type", ValueType::Token(&PICTURE_TYPE), Access::READ),
    prop("alt", ValueType::Text, READ_SET_ADD),
    prop("crop", ValueType::Text, READ_SET_ADD),
    prop("cropLeft", ValueType::Text, SET_ADD),
    prop("cropTop", ValueType::Text, SET_ADD),
    prop("cropRight", ValueType::Text, SET_ADD),
    prop("cropBottom", ValueType::Text, SET_ADD),
    prop("src", ValueType::Text, SET_ADD),
];

/// Stylesheet entry properties; `basedOn` and `next` name other entries.
pub(crate) static STYLE_PROPS: &[PropSpec] = with_scripts!(READ_SET;
    prop("name", ValueType::Text, Access::READ),
    prop("type", ValueType::Token(&STYLE_TYPE), Access::READ),
    prop("id", ValueType::Int, Access::READ),
    prop("basedOn", ValueType::Text, Access::READ),
    prop("next", ValueType::Text, Access::READ),
    prop("align", ValueType::Token(&ALIGNMENT), Access::READ),
    prop("spaceBefore", ValueType::Length(SPACING), Access::READ),
    prop("spaceAfter", ValueType::Length(SPACING), Access::READ),
    prop("keepLines", ValueType::Bool, Access::READ),
    prop("keepNext", ValueType::Bool, Access::READ),
    prop("pageBreakBefore", ValueType::Bool, Access::READ),
    prop("widowControl", ValueType::Bool, Access::READ),
    prop("outlineLvl", ValueType::Int, Access::READ),
    prop("font", ValueType::Text, READ_SET),
    prop("size", ValueType::Length(LengthSpec::FONT_SIZE), READ_SET),
    prop("bold", ValueType::Bool, READ_SET),
    prop("italic", ValueType::Bool, READ_SET),
    prop("underline", ValueType::Token(&RUN_UNDERLINE), READ_SET),
    prop("strike", ValueType::Bool, READ_SET),
    prop("dstrike", ValueType::Bool, READ_SET),
    prop("caps", ValueType::Bool, READ_SET),
    prop("smallCaps", ValueType::Bool, READ_SET),
    prop("vanish", ValueType::Bool, READ_SET),
    prop("vertAlign", ValueType::Token(&SCRIPT), READ_SET),
    prop("charSpacing", ValueType::Length(SIGNED_POINTS), READ_SET),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET),
);

/// List-definition (`\list`) properties.
pub(crate) const ABSTRACT_NUM_PROPS: &[PropSpec] = &[
    prop("id", ValueType::Int, Access::READ),
    prop("name", ValueType::Text, Access::READ),
    prop("levels", ValueType::Int, Access::READ),
];

/// List-override (`\listoverride`) properties.
pub(crate) const NUM_PROPS: &[PropSpec] = &[
    prop("id", ValueType::Int, Access::READ),
    prop("abstractNumId", ValueType::Int, Access::READ),
];

/// List-level properties.
pub(crate) const LEVEL_PROPS: &[PropSpec] = &[
    prop("ilvl", ValueType::Int, Access::READ),
    prop("numFmt", ValueType::Token(&NUMBER_FORMAT), Access::READ),
    prop("lvlText", ValueType::Text, Access::READ),
    prop("start", ValueType::Int, Access::READ),
];

const READ_SET_ADD: Access = Access {
    get: true,
    set: true,
    add: true,
};

/// A section's break kind (`\sbkN`), under the `ST_SectionMark` spelling.
pub(crate) static SECTION_TYPE: Tokens = Tokens::new(
    "section type",
    &[
        "continuous",
        "nextColumn",
        "nextPage",
        "evenPage",
        "oddPage",
    ],
    &[],
);

/// Page orientation (`\lndscpsxn`).
pub(crate) static ORIENTATION: Tokens = Tokens::new("orientation", &["portrait", "landscape"], &[]);

/// A section's vertical alignment (`\vertal*`).
pub(crate) static SECTION_VALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["top", "center", "both", "bottom"],
    &[],
);

/// Section direction.
pub(crate) static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);

/// Page extents and margins, printed as OfficeCLI prints extents.
pub(crate) const EXTENT: LengthSpec = LengthSpec::EXTENT;

static LINE_RESTART: Tokens = Tokens::new(
    "line restart",
    &["continuous", "restartPage", "restartSection"],
    &[("page", 1), ("section", 2)],
);

/// A section's page setup, under the DOCX section keys DOC uses.
pub(crate) static SECTION_PROPS: &[PropSpec] = &[
    prop("type", ValueType::Token(&SECTION_TYPE), READ_SET),
    prop("pageWidth", ValueType::Length(EXTENT), READ_SET),
    prop("pageHeight", ValueType::Length(EXTENT), READ_SET),
    prop("orientation", ValueType::Token(&ORIENTATION), READ_SET),
    prop("marginTop", ValueType::Length(SIGNED_POINTS), READ_SET),
    prop("marginBottom", ValueType::Length(SIGNED_POINTS), READ_SET),
    prop("marginLeft", ValueType::Length(EXTENT), READ_SET),
    prop("marginRight", ValueType::Length(EXTENT), READ_SET),
    prop("marginHeader", ValueType::Length(EXTENT), READ_SET),
    prop("marginFooter", ValueType::Length(EXTENT), READ_SET),
    prop("marginGutter", ValueType::Length(EXTENT), READ_SET),
    prop("columns", ValueType::Int, READ_SET),
    prop("columnSpace", ValueType::Length(EXTENT), READ_SET),
    prop("columns.separator", ValueType::Bool, Access::READ),
    prop("titlePage", ValueType::Bool, READ_SET),
    prop("pageNumFmt", ValueType::Text, READ_SET),
    prop("pageStart", ValueType::Int, READ_SET),
    prop("direction", ValueType::Token(&DIRECTION), READ_SET),
    prop("vAlign", ValueType::Token(&SECTION_VALIGN), READ_SET),
    prop("lineNumbers", ValueType::Token(&LINE_RESTART), READ_SET),
    prop("lineNumberCountBy", ValueType::Int, READ_SET),
    prop("lineNumberDistance", ValueType::Int, READ_SET),
    prop("paperSrc.first", ValueType::Int, READ_SET),
    prop("paperSrc.other", ValueType::Int, READ_SET),
];

/// A bookmark: its name.
pub(crate) static BOOKMARK_PROPS: &[PropSpec] = &[prop("name", ValueType::Text, READ_SET_ADD)];

/// A field: its type, instruction, lock and whether it has a result.
pub(crate) static FIELD_PROPS: &[PropSpec] = &[
    prop("fieldType", ValueType::Text, READ_ADD),
    prop("instruction", ValueType::Text, READ_SET_ADD),
    prop("fldLock", ValueType::Bool, Access::READ),
    prop("evaluated", ValueType::Bool, Access::READ),
    prop("text", ValueType::Text, ADD_ONLY),
    prop("name", ValueType::Text, ADD_ONLY),
    prop("id", ValueType::Text, ADD_ONLY),
    prop("format", ValueType::Text, ADD_ONLY),
    prop("hyperlink", ValueType::Bool, ADD_ONLY),
    prop("expression", ValueType::Text, ADD_ONLY),
    prop("trueText", ValueType::Text, ADD_ONLY),
    prop("falseText", ValueType::Text, ADD_ONLY),
];

/// A table of contents, from its `TOC` field's switches; each is written
/// back as the field's instruction.
pub(crate) const TOC_PROPS: &[PropSpec] = &[
    prop("levels", ValueType::Text, READ_SET),
    prop("hyperlinks", ValueType::Bool, READ_SET),
    prop("pageNumbers", ValueType::Bool, READ_SET),
    prop("instruction", ValueType::Text, READ_SET),
];

/// A tab stop's alignment, under the `ST_TabJc` spelling.
pub(crate) static TAB_VAL: Tokens = Tokens::new(
    "tab alignment",
    &["left", "center", "right", "decimal", "bar"],
    &[],
);

/// A tab stop's leader, under the `ST_TabTlc` spelling (`\tleq` reads as
/// `equal`).
pub(crate) static TAB_LEADER: Tokens = Tokens::new(
    "tab leader",
    &[
        "none",
        "dot",
        "hyphen",
        "underscore",
        "heavy",
        "middleDot",
        "equal",
    ],
    &[],
);

/// A paragraph tab stop: position in twips, alignment and leader.
pub(crate) const TAB_PROPS: &[PropSpec] = &[
    prop("pos", ValueType::Int, READ_SET_ADD),
    prop("val", ValueType::Token(&TAB_VAL), READ_SET_ADD),
    prop("leader", ValueType::Token(&TAB_LEADER), READ_SET_ADD),
];

/// A text box: its extent; its story text is the text.
pub(crate) const TEXT_BOX_PROPS: &[PropSpec] = &[
    prop("width", ValueType::Length(EXTENT), Access::READ),
    prop("height", ValueType::Length(EXTENT), Access::READ),
];

/// Text wrapping around a shape, under the OfficeCLI shape `wrap` spelling.
pub(crate) static SHAPE_WRAP: Tokens = Tokens::new(
    "shape wrap",
    &[
        "none",
        "square",
        "tight",
        "through",
        "topAndBottom",
        "behind",
        "front",
    ],
    &[],
);

/// A drawing shape: extent, position, wrapping and identity.
pub(crate) const SHAPE_PROPS: &[PropSpec] = &[
    prop("width", ValueType::Length(EXTENT), Access::READ),
    prop("height", ValueType::Length(EXTENT), Access::READ),
    prop("anchor.x", ValueType::Length(SIGNED_POINTS), Access::READ),
    prop("anchor.y", ValueType::Length(SIGNED_POINTS), Access::READ),
    prop("wrap", ValueType::Token(&SHAPE_WRAP), Access::READ),
    prop("behindDoc", ValueType::Bool, Access::READ),
    prop("geometry", ValueType::Text, Access::READ),
    prop("name", ValueType::Text, Access::READ),
];

static BREAK_TYPE: Tokens = Tokens::new(
    "break type",
    &["page", "column", "textWrapping", "line"],
    &[],
);
pub(crate) static BREAK_PROPS: &[PropSpec] = &[
    prop("breakType", ValueType::Token(&BREAK_TYPE), READ_ADD),
    prop("type", ValueType::Token(&BREAK_TYPE), ADD_ONLY),
];

const PARAGRAPH: ElementSpec<Kind> = ElementSpec {
    kind: Kind::Paragraph,
    element: crate::vocab::kind_of("paragraph"),
    aliases: &["p", "paragraph"],
    parents: &[Kind::Body, Kind::Header, Kind::Footer],
    children: &[
        Kind::Run,
        Kind::Hyperlink,
        Kind::Picture,
        Kind::Tab,
        Kind::Break,
    ],
    identities: &[],
    paths: &["/body/p[N]", "/header[N]/p[M]", "/footer[N]/p[M]"],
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

const fn identities(
    mut spec: ElementSpec<Kind>,
    identities: &'static [&'static str],
) -> ElementSpec<Kind> {
    spec.identities = identities;
    spec
}

/// The one static table shared by path resolution, query compilation and the
/// node-view projection.
pub(crate) static SPEC: FormatSpec<Kind> = {
    use Kind as K;
    FormatSpec {
        root: K::Document,
        elements: &[
            DOCUMENT,
            BODY,
            PARAGRAPH,
            RUN,
            element(
                K::Table,
                "table",
                &["table", "tbl"],
                &[K::Body],
                &[K::Row],
                &["/body/tbl[N]"],
                TABLE_PROPS,
            ),
            element(
                K::Row,
                "row",
                &["row", "tr"],
                &[K::Table],
                &[K::Cell],
                &["/body/tbl[N]/tr[M]"],
                ROW_PROPS,
            ),
            element(
                K::Cell,
                "cell",
                &["cell", "tc"],
                &[K::Row],
                &[],
                &["/body/tbl[N]/tr[M]/tc[K]"],
                CELL_PROPS,
            ),
            identities(
                element(
                    K::Header,
                    "header",
                    &["header"],
                    &[K::Document],
                    // Story paragraphs are addressed by path and listed by
                    // views; unscoped `p` queries stay in the main story.
                    &[],
                    &["/header[N]", "/header[@type=T]"],
                    STORY_PROPS,
                ),
                &["type"],
            ),
            identities(
                element(
                    K::Footer,
                    "footer",
                    &["footer"],
                    &[K::Document],
                    // Story paragraphs are addressed by path and listed by
                    // views; unscoped `p` queries stay in the main story.
                    &[],
                    &["/footer[N]", "/footer[@type=T]"],
                    STORY_PROPS,
                ),
                &["type"],
            ),
            identities(
                element(
                    K::Footnote,
                    "footnote",
                    &["footnote"],
                    &[K::Document],
                    &[],
                    &["/footnote[N]"],
                    NOTE_PROPS,
                ),
                &["footnoteId"],
            ),
            identities(
                element(
                    K::Endnote,
                    "endnote",
                    &["endnote"],
                    &[K::Document],
                    &[],
                    &["/endnote[N]"],
                    NOTE_PROPS,
                ),
                &["endnoteId"],
            ),
            element(
                K::Comments,
                "comments",
                &["comments"],
                &[K::Document],
                &[K::Comment],
                &["/comments"],
                &[],
            ),
            identities(
                element(
                    K::Comment,
                    "comment",
                    &["comment"],
                    &[K::Comments],
                    &[],
                    &["/comments/comment[N]"],
                    COMMENT_PROPS,
                ),
                &["commentId"],
            ),
            element(
                K::Hyperlink,
                "hyperlink",
                &["hyperlink"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/hyperlink[M]"],
                HYPERLINK_PROPS,
            ),
            element(
                K::Picture,
                "picture",
                &["image", "img", "picture"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/picture[M]"],
                PICTURE_PROPS,
            ),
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
                K::Numbering,
                "numbering",
                &["numbering"],
                &[K::Document],
                &[K::AbstractNum, K::Num],
                &["/numbering"],
                &[],
            ),
            identities(
                element(
                    K::AbstractNum,
                    "abstractNum",
                    &["abstractnum"],
                    &[K::Numbering],
                    &[K::Level],
                    &["/numbering/abstractNum[N]"],
                    ABSTRACT_NUM_PROPS,
                ),
                &["id"],
            ),
            identities(
                element(
                    K::Num,
                    "num",
                    &["num"],
                    &[K::Numbering],
                    &[],
                    &["/numbering/num[N]"],
                    NUM_PROPS,
                ),
                &["id"],
            ),
            identities(
                element(
                    K::Level,
                    "level",
                    &["level", "lvl"],
                    &[K::AbstractNum],
                    &[],
                    &["/numbering/abstractNum[N]/level[L]"],
                    LEVEL_PROPS,
                ),
                &["ilvl"],
            ),
            element(
                K::Section,
                "section",
                &["section"],
                &[K::Document],
                &[],
                &["/section[N]"],
                SECTION_PROPS,
            ),
            identities(
                element(
                    K::Bookmark,
                    "bookmark",
                    &["bookmark"],
                    &[K::Document],
                    &[],
                    &["/bookmark[N]", "/bookmark[@name=X]"],
                    BOOKMARK_PROPS,
                ),
                &["name"],
            ),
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
                &[K::Paragraph],
                &[],
                &["/body/p[N]/tab[M]"],
                TAB_PROPS,
            ),
            element(
                K::TextBox,
                "textbox",
                &["textbox"],
                &[K::Body],
                &[],
                &["/body/textbox[N]"],
                TEXT_BOX_PROPS,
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
                K::Break,
                "break",
                &["br", "break", "pagebreak"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/break[M]"],
                BREAK_PROPS,
            ),
        ],
        gaps: &[
            GapSpec {
                subject: Subject::ElementWire("formfield"),
                code: crate::Code::UnsupportedCapability,
                follow_up: "follow-up: RTF form fields (FORMTEXT, FORMCHECKBOX, FORMDROPDOWN) as formfield nodes and their writes",
                reason: "RTF form fields are read by the native model but not yet projected into generic paths and queries",
            },
            read_gap("ole"),
            GapSpec {
                subject: Subject::ElementWire("equation"),
                code: crate::Code::UnsupportedCapability,
                follow_up: "follow-up: RTF EQ fields and math zones as equation nodes",
                reason: "RTF equation fields and math zones are read by the native model but not yet projected",
            },
            GapSpec {
                subject: Subject::ElementWire("revision"),
                code: crate::Code::UnsupportedCapability,
                follow_up: "follow-up: RTF revision nodes and accept/reject",
                reason: "RTF revision marks are read by the native model but not yet projected",
            },
            GapSpec {
                subject: Subject::ElementWire("sdt"),
                code: crate::Code::UnsupportedPath,
                follow_up: "none: content controls are DOCX-only",
                reason: "Rich Text Format has no structured document tags",
            },
            GapSpec {
                subject: Subject::ElementWire("watermark"),
                code: crate::Code::UnsupportedCapability,
                follow_up: "follow-up: the RTF header WordArt watermark",
                reason: "a watermark is a header shape the story reads do not project",
            },
            // OfficeCLI elements the RTF adapter has no kind for.
            word_family_gap(
                "chart",
                "RTF charts as chart nodes",
                "embedded charts are kept as objects; they are not projected as chart nodes",
            ),
            word_family_gap(
                "series",
                "RTF charts as chart nodes",
                "chart series follow the chart gap",
            ),
            word_family_gap(
                "axis",
                "RTF charts as chart nodes",
                "chart axes follow the chart gap",
            ),
            word_family_gap(
                "bookmarkEnd",
                "not supported yet",
                "a bookmark is one node over its start and end; a standalone end marker is not addressed on its own",
            ),
            word_family_gap(
                "permStart",
                "not supported yet",
                "RTF editing-permission ranges are not projected as nodes",
            ),
            word_family_gap(
                "ptab",
                "not supported yet",
                "positional tabs are not projected as nodes",
            ),
            word_family_gap(
                "col",
                "not supported yet",
                "table columns are not nodes; cell widths are read on each cell",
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
    }
};

check_format_spec!(SPEC);

const _: () = assert!(
    SPEC.elements.len() <= 128,
    "a query kind set holds 128 kinds"
);

/// A gap for an OfficeCLI Word element the table has no kind for: naming
/// it is `unsupported_capability`.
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

const fn read_gap(element: &'static str) -> GapSpec {
    GapSpec {
        subject: Subject::ElementWire(element),
        code: crate::Code::UnsupportedCapability,
        follow_up: "unified RTF retained-node projection",
        reason: "this native RTF concept is not yet integrated into generic paths and queries",
    }
}

/// Elements the unified RTF writer can update.
pub(crate) const SETTABLE: &[&str] = &[
    "p", "r", "tbl", "tr", "tc", "header", "footer", "footnote", "endnote", "comment", "section",
    "bookmark", "field", "toc", "tab", "style", "picture",
];
/// Elements the unified RTF writer creates.
pub(crate) const ADDABLE: &[&str] = &[
    "p",
    "r",
    "tab",
    "tbl",
    "tr",
    "tc",
    "picture",
    "hyperlink",
    "bookmark",
    "field",
    "header",
    "footer",
    "footnote",
    "endnote",
    "break",
];
/// Elements the unified RTF writer removes.
pub(crate) const REMOVABLE: &[&str] = &[
    "p",
    "r",
    "picture",
    "bookmark",
    "tab",
    "tbl",
    "tr",
    "field",
    "hyperlink",
    "header",
    "footer",
    "footnote",
    "endnote",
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

const RICH_RUN: &str = "RTF rich run preservation";
const RICH_PARAGRAPH: &str = "RTF rich paragraph preservation";
const TABLE_EDITOR: &str = "follow-up: native RTF table structure editor";
const STORY_EDITOR: &str = "follow-up: native RTF story lifecycle editor";
const FIELD_EDITOR: &str = "follow-up: native RTF field instruction editor";
const PICTURE_EDITOR: &str = "follow-up: RTF pictures in tables, notes, headers and footers";
const STYLE_EDITOR: &str = "follow-up: native RTF style application";
const LIST_EDITOR: &str = "follow-up: native RTF list editor";

/// RTF write refusals that the format-level verb support would otherwise
/// hide: every element the reader projects but the native editor cannot yet
/// change, and every source closure the native editors refuse.
pub(crate) static WRITE_GAPS: [GapSpec; 25] = [
    operation_gap(
        "get",
        "metadata",
        "path-read",
        "File::metadata(); /metadata node reads with the shared metadata vocabulary",
        "`set(\"/metadata\", ..)` writes the `\\info` group (root-metadata keys); the path is set-only, and reads go through File::metadata()",
    ),
    operation_gap(
        "set",
        "run",
        "native-source-closure",
        RICH_RUN,
        "changed run text/formatting requires an ordinary uncompressed body without dependent destinations, review content, inline line breaks or paragraph style/list references; run text containing paragraph/line-break controls, native mixed-operation composition and durable replay remain unsupported; opaque body syntax is preserved when outside changed source spans with projectable UTF-8 anchors",
    ),
    operation_gap(
        "set",
        "paragraph",
        "native-source-closure",
        RICH_PARAGRAPH,
        "paragraph text, alignment and layout updates require the native editor to prove the source formatting and destination closure",
    ),
    operation_gap(
        "remove",
        "paragraph",
        "native-source-closure",
        RICH_PARAGRAPH,
        "paragraph removal requires the native editor to prove an ordinary literal body and retain every unselected source boundary",
    ),
    operation_gap(
        "add",
        "paragraph",
        "native-source-closure",
        RICH_PARAGRAPH,
        "paragraph insertion requires the native editor to prove the ordinary literal body and preserve every unselected source boundary",
    ),
    operation_gap(
        "swap",
        "body",
        "native-source-closure",
        RICH_PARAGRAPH,
        "paragraph swapping requires the native editor to prove an ordinary plain body and preserve paragraph order and boundaries",
    ),
    operation_gap(
        "remove",
        "run",
        "native-source-closure",
        RICH_RUN,
        "run removal preserves containing paragraphs through native empty text replacement; dependent destinations, compressed transport, inline line breaks, paragraph style/list references and opaque syntax overlapping changed source spans remain unsupported; opaque boundary anchors are projected through text edits",
    ),
    operation_gap(
        "move",
        "run",
        "native-run-edit",
        "RTF atomic native run edits",
        "run reordering requires an atomic native character-run editor that preserves paragraph boundaries and formatting controls",
    ),
    operation_gap(
        "swap",
        "run",
        "native-run-edit",
        "RTF atomic native run edits",
        "run swapping requires an atomic native character-run editor that preserves paragraph boundaries and formatting controls",
    ),
    operation_gap(
        "set",
        "paragraph",
        "style-application",
        STYLE_EDITOR,
        "paragraph `numId` and `numLevel` are read-only because applying a list requires its numbering definition",
    ),
    operation_gap(
        "set",
        "run",
        "style-application",
        STYLE_EDITOR,
        "run `rStyle` is read-only: applying a character style requires emitting its formatting with the `\\cs` handle",
    ),
    operation_gap(
        "get",
        "paragraph",
        "table-cell-paragraphs",
        TABLE_EDITOR,
        "table cells expose their flat text story; per-paragraph cell nodes (`tc/p`) are not projected",
    ),
    operation_gap(
        "set",
        "cell",
        "native-source-closure",
        TABLE_EDITOR,
        "cell text is spliced into the retained source; cells whose text range contains paragraph resets, destinations or unbalanced groups, nested-table cells, compressed or non-ASCII transports are refused, and cell formatting requires separate edits on unmerged rows with explicit definitions",
    ),
    operation_gap(
        "set",
        "table",
        "native-table-structure",
        TABLE_EDITOR,
        "table formatting requires explicit row definitions without merges or nested tables",
    ),
    operation_gap(
        "set",
        "header",
        "native-source-closure",
        STORY_EDITOR,
        "text of a header or footer with several paragraphs is set through `/header[N]/p[M]`; tables and bookmarks cannot be added there",
    ),
    operation_gap(
        "set",
        "footnote",
        "native-source-closure",
        STORY_EDITOR,
        "text alone is spliced into the retained note, and notes with drawings, fields or page breaks refuse it; tables and bookmarks cannot be added to a note",
    ),
    operation_gap(
        "add",
        "comment",
        "native-story-lifecycle",
        STORY_EDITOR,
        "the native RTF editor cannot insert or remove comments",
    ),
    operation_gap(
        "set",
        "hyperlink",
        "native-field-editor",
        FIELD_EDITOR,
        "hyperlink targets and results are read-only field metadata",
    ),
    operation_gap(
        "remove",
        "picture",
        "native-source-closure",
        PICTURE_EDITOR,
        "picture removal requires isolated body picture groups or complete Word compatibility pairs",
    ),
    operation_gap(
        "set",
        "style",
        "native-stylesheet-editor",
        STYLE_EDITOR,
        "only character formatting on existing unlocked paragraph and character styles can be changed by name. Existing text keeps its own formatting.",
    ),
    operation_gap(
        "add",
        "style",
        "native-stylesheet-editor",
        STYLE_EDITOR,
        "the native RTF editor cannot add or remove stylesheet entries",
    ),
    operation_gap(
        "set",
        "abstractNum",
        "native-list-editor",
        LIST_EDITOR,
        "list definitions, overrides and levels are read-only",
    ),
    operation_gap(
        "add",
        "abstractNum",
        "native-list-editor",
        LIST_EDITOR,
        "the native RTF editor cannot add or remove lists",
    ),
    operation_gap(
        "get",
        "body",
        "table-order",
        TABLE_EDITOR,
        "the native model keeps tables apart from the paragraph flow, so `/body` lists paragraphs before tables rather than in source order",
    ),
    operation_gap(
        "set",
        "cell",
        "nested-table-cells",
        TABLE_EDITOR,
        "nested-table cells are neither projected nor editable",
    ),
];
