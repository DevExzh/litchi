//! The DOCX element kinds and their spec table.
//!
//! [`Kind`] names every element the adapter resolves, plus the WordprocessingML
//! elements OfficeCLI has that Litchi cannot read through this adapter yet;
//! those carry a [`GapSpec`] with the follow-up that closes them, so path
//! resolution and query compilation report `unsupported_capability` and
//! `capabilities()` lists them. [`SPEC`] holds one [`ElementSpec`] per kind,
//! at the kind's index, checked at compile time by `check_format_spec!`.
//!
//! The property tables use OfficeCLI's key names and order
//! (`WordHandler.Navigation.cs`: `ParagraphToNode`, `RunToNode`,
//! `TableToNode`, `ReadRowProps`, `ReadCellProps`, `SdtBlockToNode`,
//! `HyperlinkToNode`, `GetRootNode`), restricted to the keys the leaf's typed
//! direct properties answer.

use crate::error::Code;
use crate::node::spec::{ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec};
use crate::path::navigate::ElementKind;
use crate::path::vocabulary::{self, Vocabulary};
use crate::registry::Constraint;
use crate::value::{ColorContext, LengthContext, LengthSpec, LengthStyle, Tokens, ValueType};

use litchi_docx::run_effects::EffectKind;

use super::setters::character::{self, Character as C};
use super::setters::frame::{self, Field as Frame};
use super::setters::{LayoutKey, ParagraphEdge, Setter};

/// The element kinds of a DOCX document.
///
/// Most kinds are read by this adapter. The others exist in
/// WordprocessingML and OfficeCLI but are capability gaps here: resolving
/// one is `unsupported_capability` with its follow-up.
///
/// ```
/// use litchi_ops::format::docx::Kind;
///
/// assert_eq!(Kind::Paragraph.type_name(), "paragraph");
/// assert!(Kind::Theme.is_gap());
/// assert!(!Kind::Header.is_gap());
/// assert!(!Kind::Run.is_gap());
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Kind {
    /// The document root, `/` (type `document`).
    Document,
    /// The main story's body, `/body`.
    Body,
    /// A paragraph, `p[N]`: a `w:p` that is not a display equation.
    Paragraph,
    /// A run, `r[N]`: one of the paragraph's addressable runs.
    Run,
    /// A direct `w:hyperlink` child of a paragraph, `hyperlink[N]`.
    Hyperlink,
    /// A table, `tbl[N]`.
    Table,
    /// A table row, `tr[N]`.
    Row,
    /// A table cell, `tc[N]`.
    Cell,
    /// A block content control, `sdt[N]`.
    Sdt,
    /// An equation: display math of a block container, `oMathPara[N]` (an
    /// `m:oMathPara`, bare or held in a `w:p`), inline math of a
    /// paragraph, `oMath[N]` (an `m:oMath` outside a math paragraph), or an
    /// OLE equation object of a paragraph, `equation[N]` (a MathType or
    /// Equation Editor 3.0 `w:object`).
    Equation,
    /// A body-level section break (`w:sectPr`), `section[N]`.
    Section,
    /// A header part.
    Header,
    /// A footer part.
    Footer,
    /// The footnotes part.
    Footnotes,
    /// A footnote.
    Footnote,
    /// The endnotes part.
    Endnotes,
    /// An endnote.
    Endnote,
    /// The comments part.
    Comments,
    /// A comment.
    Comment,
    /// The styles part.
    Styles,
    /// One style.
    Style,
    /// The numbering part.
    Numbering,
    /// An abstract numbering definition.
    AbstractNum,
    /// A numbering instance.
    Num,
    /// A numbering level.
    Level,
    /// The settings part (gap).
    Settings,
    /// The theme part (gap).
    Theme,
    /// A bookmark.
    Bookmark,
    /// A field.
    Field,
    /// A legacy form field.
    FormField,
    /// An inline picture.
    Picture,
    /// A chart of a paragraph.
    Chart,
    /// An embedded OLE object.
    Ole,
    /// A table of contents.
    Toc,
    /// A tracked revision.
    Revision,
    /// The watermark.
    Watermark,
    /// A text box.
    TextBox,
    /// A drawing shape.
    Shape,
    /// A run break.
    Break,
    /// A paragraph tab stop.
    Tab,
    /// A SmartArt graphic, addressed document-wide.
    SmartArt,
    /// A series of a chart.
    Series,
    /// An axis of a chart.
    Axis,
    /// A content node of a SmartArt graphic.
    Node,
    /// A grid column of a table, `col[N]`: a `w:gridCol` of
    /// `w:tblGrid` and the cells at its slot.
    Column,
    /// End of a bookmark.
    BookmarkEnd,
    /// Start of a range permission.
    PermStart,
    /// End of a range permission.
    PermEnd,
    /// Absolute position tab in a run.
    Ptab,
}

impl Kind {
    /// The unified element kind of this kind.
    #[must_use]
    pub fn element_kind(self) -> crate::vocab::ElementKind {
        SPEC.elements[self as usize].element
    }
    /// The kind's spec entry.
    pub(crate) fn spec(self) -> &'static ElementSpec<Self> {
        &SPEC.elements[self as usize]
    }

    /// The OfficeCLI `type` of elements of this kind (`paragraph`, `cell`).
    #[must_use]
    pub fn type_name(self) -> &'static str {
        self.spec().name()
    }

    /// Whether the format has the kind but this adapter cannot read it yet:
    /// resolving it is `unsupported_capability`.
    #[must_use]
    pub fn is_gap(self) -> bool {
        self.spec().gap.is_some()
    }

    /// The leaf block kind of a kind that is a direct child of a block
    /// container (the body, a cell, a content control).
    pub(crate) const fn block_kind(self) -> Option<litchi_docx::BlockKind> {
        Some(match self {
            Self::Paragraph => litchi_docx::BlockKind::Paragraph,
            Self::Table => litchi_docx::BlockKind::Table,
            Self::Sdt => litchi_docx::BlockKind::ContentControl,
            Self::Equation => litchi_docx::BlockKind::Equation,
            Self::Section => litchi_docx::BlockKind::SectionProperties,
            _ => return None,
        })
    }

    /// The kind of a leaf block, or `None` for the blocks the adapter does
    /// not address (`w:altChunk` anchors and unknown children).
    pub(crate) fn of_block(kind: litchi_docx::BlockKind) -> Option<Self> {
        match kind {
            litchi_docx::BlockKind::Paragraph => Some(Self::Paragraph),
            litchi_docx::BlockKind::Table => Some(Self::Table),
            litchi_docx::BlockKind::ContentControl => Some(Self::Sdt),
            litchi_docx::BlockKind::Equation => Some(Self::Equation),
            litchi_docx::BlockKind::SectionProperties => Some(Self::Section),
            _ => None,
        }
    }

    /// The name a path step uses for the kind: the vocabulary's canonical
    /// name, except display equations, which OfficeCLI writes `oMathPara`
    /// (an alias of `equation`).
    pub(crate) fn step_name(self) -> &'static str {
        match self {
            Self::Equation => "oMathPara",
            _ => self.name(),
        }
    }

    /// The name a path step uses for the kind under a parent of kind
    /// `parent`: an equation of a paragraph is inline math, which OfficeCLI
    /// writes `oMath`.
    pub(crate) fn step_name_under(self, parent: Option<Self>) -> &'static str {
        match (self, parent) {
            (Self::Equation, Some(Self::Paragraph)) => "oMath",
            _ => self.step_name(),
        }
    }

    /// Whether a path step names the kind without an index (`/body`).
    pub(crate) const fn is_singleton(self) -> bool {
        matches!(
            self,
            Self::Body
                | Self::Comments
                | Self::Styles
                | Self::Numbering
                | Self::Footnotes
                | Self::Endnotes
                | Self::Watermark
        )
    }
}

/// Declares the canonical vocabulary name of every kind.
macro_rules! names {
    ($($kind:ident => $canonical:literal,)+) => {
        impl ElementKind for Kind {
            const VOCABULARY: &'static Vocabulary = &vocabulary::WORD;
            const ROOT: Self = Self::Document;

            fn from_name(name: &str) -> Option<Self> {
                match name {
                    $($canonical => Some(Self::$kind),)+
                    _ => None,
                }
            }

            fn name(self) -> &'static str {
                match self {
                    $(Self::$kind => $canonical,)+
                }
            }

            fn public_identity(self, key: &str) -> bool {
                matches!(self,Self::Revision | Self::BookmarkEnd | Self::PermStart | Self::PermEnd) && key.eq_ignore_ascii_case("id")
            }

            fn ordinal(self) -> u8 {
                self as u8
            }
        }
    };
}

names! {
    Document => "document",
    Body => "body",
    Paragraph => "p",
    Run => "r",
    Hyperlink => "hyperlink",
    Table => "tbl",
    Row => "tr",
    Cell => "tc",
    Sdt => "sdt",
    Equation => "equation",
    Section => "section",
    Header => "header",
    Footer => "footer",
    Footnotes => "footnotes",
    Footnote => "footnote",
    Endnotes => "endnotes",
    Endnote => "endnote",
    Comments => "comments",
    Comment => "comment",
    Styles => "styles",
    Style => "style",
    Numbering => "numbering",
    AbstractNum => "abstractNum",
    Num => "num",
    Level => "level",
    Settings => "settings",
    Theme => "theme",
    Bookmark => "bookmark",
    Field => "field",
    FormField => "formfield",
    Picture => "picture",
    Chart => "chart",
    Ole => "ole",
    Toc => "toc",
    Revision => "revision",
    Watermark => "watermark",
    TextBox => "textbox",
    Shape => "shape",
    Break => "break",
    Tab => "tab",
    SmartArt => "smartart",
    Series => "series",
    Axis => "axis",
    Node => "node",
    Column => "col",
    BookmarkEnd => "bookmarkEnd",
    PermStart => "permStart",
    PermEnd => "permEnd",
    Ptab => "ptab",
}

// ---------------------------------------------------------------------------
// Closed vocabularies
// ---------------------------------------------------------------------------

/// Paragraph `align`: `ST_Jc`, with `both` read back as `justify` as
/// OfficeCLI does.
pub(crate) static ALIGN: Tokens = Tokens::new(
    "paragraph alignment",
    &[
        "left",
        "center",
        "right",
        "justify",
        "start",
        "end",
        "distribute",
        "mediumKashida",
        "highKashida",
        "lowKashida",
        "thaiDistribute",
        "numTab",
    ],
    &[("both", 3)],
);

/// `lineRule`: `ST_LineSpacingRule`.
pub(crate) static LINE_RULE: Tokens = Tokens::new("line rule", &["auto", "exact", "atLeast"], &[]);

/// `direction`: `rtl` or `ltr`, from `w:bidi` (paragraphs) or `w:rtl` (runs).
pub(crate) static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);

/// A direction under names that also take a switch, such as `bidi`.
pub(crate) static SWITCHED_DIRECTION: Tokens = Tokens::new(
    "direction",
    &["ltr", "rtl"],
    &[
        ("0", 0),
        ("1", 1),
        ("false", 0),
        ("left-to-right", 0),
        ("lefttoright", 0),
        ("right-to-left", 1),
        ("righttoleft", 1),
        ("true", 1),
    ],
);

pub(crate) use crate::format::word::UNDERLINE;

/// Run `highlight`: `ST_HighlightColor`.
pub(crate) static HIGHLIGHT: Tokens = Tokens::new(
    "highlight",
    &[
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
        "none",
    ],
    &[],
);

pub(crate) use crate::format::word::FONT_HINT;

/// `font.*Theme`: `ST_Theme`.
pub(crate) static THEME_FONT: Tokens = Tokens::new(
    "theme font",
    &[
        "majorEastAsia",
        "majorBidi",
        "majorAscii",
        "majorHAnsi",
        "minorEastAsia",
        "minorBidi",
        "minorAscii",
        "minorHAnsi",
    ],
    &[],
);

/// Table `align` and row `rowAlign`: `ST_JcTable`.
pub(crate) static TABLE_ALIGN: Tokens = Tokens::new(
    "table alignment",
    &["center", "end", "left", "right", "start"],
    &[],
);

/// Table `layout`, read back as OfficeCLI writes it (`autofit`, not `auto`).
pub(crate) static TABLE_LAYOUT: Tokens = Tokens::new("table layout", &["fixed", "autofit"], &[]);

/// Row `height.rule`: `ST_HeightRule`.
pub(crate) static HEIGHT_RULE: Tokens =
    Tokens::new("height rule", &["auto", "exact", "atLeast"], &[]);

/// Cell `valign`: `ST_VerticalJc`.
pub(crate) static VALIGN: Tokens = Tokens::new(
    "cell vertical alignment",
    &["top", "center", "both", "bottom"],
    &[],
);

/// Cell `vmerge` and `hmerge`: `ST_Merge`.
pub(crate) static MERGE: Tokens = Tokens::new("merge", &["restart", "continue"], &[]);

static TEXT_ALIGNMENT: Tokens = Tokens::new(
    "text alignment",
    &["top", "center", "baseline", "bottom", "auto"],
    &[],
);
static TEXTBOX_TIGHT_WRAP: Tokens = Tokens::new(
    "textbox tight wrap",
    &[
        "none",
        "allLines",
        "firstAndLastLine",
        "firstLineOnly",
        "lastLineOnly",
    ],
    &[],
);

/// Paragraph and cell `textDirection` (`ST_TextDirection`).
pub(crate) static TEXT_DIRECTION: Tokens = Tokens::new(
    "text direction",
    &[
        "tb", "rl", "lr", "tbV", "rlV", "lrV", "btLr", "lrTb", "lrTbV", "tbLrV", "tbRl", "tbRlV",
    ],
    &[],
);

// ---------------------------------------------------------------------------
// Length types
// ---------------------------------------------------------------------------

/// Paragraph spacing: non-negative, printed in points (`12pt`), as
/// OfficeCLI's `FormatWordSpacingNonNegative` prints it.
pub(crate) const SPACING: LengthSpec = LengthSpec::new(LengthContext::Extent, LengthStyle::Points);

/// Indents, baseline offsets and character spacing: signed, printed in
/// points (`-18pt`), as `FormatWordSpacing` prints them.
pub(crate) const SIGNED_POINTS: LengthSpec =
    LengthSpec::new(LengthContext::Emu, LengthStyle::Points);

// ---------------------------------------------------------------------------
// Property tables
// ---------------------------------------------------------------------------

/// One writable DOCX declaration.  The same typed setter can construct a
/// property on a newly added node and update it on an existing node, so the
/// registry exposes both operations.  The read projection is still emitted
/// in declaration order, so adding a write-only key at the end of a table
/// does not change any existing node property index.
const fn writable(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
    clear: bool,
) -> crate::registry::Entry<Setter> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::SetAndAdd(setter),
        constraint,
        clear,
    }
}

/// A property accepted only while creating a paragraph's initial run.
///
/// These rows deliberately live after the paragraph's established read and
/// write projection.  They are consumed by the structural `add` handler when
/// it builds the first `NewRun`; an existing paragraph never exposes them as
/// direct paragraph properties.
const fn add_only_run(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    crate::registry::Entry {
        spec,
        access: crate::registry::Access::Add(setter),
        constraint,
        clear: true,
    }
}

/// A read property that also seeds a newly added element.
const fn read_add(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::Add(setter),
        constraint,
        clear: false,
    }
}

/// A property accepted only while adding an element.
const fn add_only(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    crate::registry::Entry {
        spec,
        access: crate::registry::Access::Add(setter),
        constraint,
        clear: false,
    }
}

/// A property that `get` reads and `set` writes, and `add` does not seed.
const fn read_set(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::Set(setter),
        constraint,
        clear: false,
    }
}

/// A property that `get` reads, `set` writes and `add` seeds, with no clear
/// (`listStyle` and `start` on a new paragraph).
const fn read_set_add(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::SetAndAdd(setter),
        constraint,
        clear: false,
    }
}

/// A write-only property that `set` writes and `add` seeds (table
/// borders); `null` removes it.
const fn write_set_add(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    crate::registry::Entry {
        spec,
        access: crate::registry::Access::SetAndAdd(setter),
        constraint,
        clear: true,
    }
}

/// A write-only property that only `set` writes (the row
/// height rules, which read back as `height` and `height.rule`).
const fn write_set(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    crate::registry::Entry {
        spec,
        access: crate::registry::Access::Set(setter),
        constraint,
        clear: true,
    }
}

/// One write-only property declaration.  Text has a dedicated write handler
/// but is intentionally absent from the read model; the appended registry
/// row keeps all pre-existing paragraph/run read indices stable.
const fn write_only(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
) -> crate::registry::Entry<Setter> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    crate::registry::Entry {
        spec,
        access: crate::registry::Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear: true,
    }
}

// Document defaults use the same types and domains as direct formatting.
const fn default_property(
    name: &'static str,
    source: PropSpec,
    setter: Setter,
) -> crate::registry::Entry<Setter> {
    let mut entry = read_set(name, source.ty, setter, source.admission.constraint);
    entry.clear = true;
    entry
}

const fn theme_property(name: &'static str, ty: ValueType) -> crate::registry::Entry<Setter> {
    let constraint = match ty {
        ValueType::Text => Constraint::Chars { max: 256 },
        _ => Constraint::None,
    };
    read_set(name, ty, Setter::Theme, constraint)
}

// `GetRootNode`: document properties, defaults and theme.
crate::registry::registry! {
    pub(crate) DOCUMENT_PROPS, DOCUMENT_REGISTRY: Setter {
    crate::registry::Entry::read(PropSpec::new("title", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("author", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("subject", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("keywords", ValueType::List)),
    crate::registry::Entry::read(PropSpec::new("description", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("category", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("lastModifiedBy", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("revisionNumber", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("created", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("modified", ValueType::Text)),
    // `ExtendedPropertiesHandler`: the application properties.
    crate::registry::Entry::read(PropSpec::new("extended.template", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("extended.manager", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("extended.company", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("extended.application", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("extended.applicationVersion", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("extended.pages", ValueType::Int)),
    crate::registry::Entry::read(PropSpec::new("extended.words", ValueType::Int)),
    crate::registry::Entry::read(PropSpec::new("extended.characters", ValueType::Int)),
    crate::registry::Entry::read(PropSpec::new("extended.lines", ValueType::Int)),
    crate::registry::Entry::read(PropSpec::new("extended.paragraphs", ValueType::Int)),
    crate::registry::Entry::read(PropSpec::new("extended.totalTime", ValueType::Int)),
    // ECMA-376 §17.3.2.26 gives theme references precedence over explicit
    // faces. Editing explicit names leaves theme bindings intact.
    default_property("docDefaults.font", RUN_PROPS[index_of(RUN_PROPS, "font.latin")], Setter::RunFontLatin),
    default_property("docDefaults.font.eastAsia", RUN_PROPS[index_of(RUN_PROPS, "font.ea")], Setter::RunFontEastAsia),
    default_property("docDefaults.font.hAnsi", RUN_PROPS[index_of(RUN_PROPS, "font.hAnsi")], Setter::RunFontHAnsi),
    default_property("docDefaults.font.complexScript", RUN_PROPS[index_of(RUN_PROPS, "font.cs")], Setter::RunFontComplexScript),
    default_property("docDefaults.fontSize", RUN_PROPS[index_of(RUN_PROPS, "size")], Setter::RunSize),
    default_property("docDefaults.color", RUN_PROPS[index_of(RUN_PROPS, "color")], Setter::RunColor),
    default_property("docDefaults.bold", RUN_PROPS[index_of(RUN_PROPS, "bold")], Setter::RunBold),
    default_property("docDefaults.italic", RUN_PROPS[index_of(RUN_PROPS, "italic")], Setter::RunItalic),
    default_property("docDefaults.rtl", PropSpec::new("rtl", ValueType::Bool), Setter::ParagraphDirection),
    default_property("docDefaults.alignment", PARAGRAPH_PROPS[index_of(PARAGRAPH_PROPS, "align")], Setter::ParagraphAlign),
    default_property("docDefaults.spaceBefore", PARAGRAPH_PROPS[index_of(PARAGRAPH_PROPS, "spaceBefore")], Setter::ParagraphSpaceBefore),
    default_property("docDefaults.spaceAfter", PARAGRAPH_PROPS[index_of(PARAGRAPH_PROPS, "spaceAfter")], Setter::ParagraphSpaceAfter),
    default_property("docDefaults.lineSpacing", PARAGRAPH_PROPS[index_of(PARAGRAPH_PROPS, "lineSpacing")], Setter::ParagraphLineSpacing),
    theme_property("theme.color.dk1", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.lt1", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.dk2", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.lt2", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.accent1", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.accent2", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.accent3", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.accent4", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.accent5", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.accent6", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.hlink", ValueType::Color(ColorContext::Word)),
    theme_property("theme.color.folHlink", ValueType::Color(ColorContext::Word)),
    theme_property("theme.font.major.latin", ValueType::Text),
    theme_property("theme.font.major.eastAsia", ValueType::Text),
    theme_property("theme.font.minor.latin", ValueType::Text),
    theme_property("theme.font.minor.eastAsia", ValueType::Text),
    crate::registry::Entry::read(PropSpec::new("theme.name", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("theme.colorScheme", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("theme.fontScheme", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("theme.formatScheme", ValueType::Text)),
    }
}

/// Keep the metadata indexes and append the document settings in registry order.
pub(crate) static DOCUMENT_ROOT_PROPS: &[PropSpec] = &{
    let metadata: [PropSpec; DOCUMENT_PROPS.len()] =
        crate::format::metadata::root_capability(DOCUMENT_PROPS);
    let mut all = [metadata[0];
        DOCUMENT_PROPS.len() + super::settings::PROPS.len() + super::layout::PROPS.len()];
    let (head, tail) = all.split_at_mut(metadata.len());
    head.copy_from_slice(&metadata);
    let (settings, layout) = tail.split_at_mut(super::settings::PROPS.len());
    settings.copy_from_slice(super::settings::PROPS);
    layout.copy_from_slice(super::layout::PROPS);
    all
};

// ECMA-376 §17.3.1.26 places the paragraph mark's rPr inside pPr.
// The mark has its own values but shares the run vocabulary and codecs.
macro_rules! mark {
    ($key:literal) => {{
        const INDEX: usize = index_of(RUN_PROPS, $key);
        const _: () = assert!(INDEX <= u8::MAX as usize);
        let source = RUN_PROPS[INDEX];
        writable(
            concat!("markRPr.", $key),
            source.ty,
            Setter::ParagraphMark(INDEX as u8),
            source.admission.constraint,
            true,
        )
    }};
}

static INSERTION: Tokens = Tokens::new("revision type on add", &["ins"], &[]);

const fn paragraph_registry<const N: usize>(
    entries: [crate::registry::Entry<Setter>; N],
) -> crate::registry::Table<Setter, N, 1> {
    let mut entry = 0;
    while !matches!(
        entries[entry].access,
        crate::registry::Access::SetAndAdd(Setter::ParagraphTabs)
    ) {
        entry += 1;
    }
    crate::registry::Table::new(
        entries,
        [crate::registry::Alias {
            name: "tabstops",
            entry,
        }],
    )
}

// `ParagraphToNode`, in its order. `numId` and `numLevel` are strings
// there, `outlineLvl` an int.
#[rustfmt::skip]
pub(crate) static PARAGRAPH_REGISTRY: crate::registry::Table<Setter, 158, 1> =
    paragraph_registry([
    crate::registry::Entry::read(PropSpec::new("paraId", ValueType::Text)),
    writable("style", ValueType::Text, Setter::ParagraphStyle, Constraint::NotEmpty, true),
    // `styleId` writes the id; `styleName` reads the style's
    // display name and writes a style named by id or display name.
    writable("styleId", ValueType::Text, Setter::ParagraphStyle, Constraint::NotEmpty, true),
    writable("styleName", ValueType::Text, Setter::ParagraphStyle, Constraint::NotEmpty, true),
    writable("align", ValueType::Token(&ALIGN), Setter::ParagraphAlign, Constraint::None, true),
    writable("spaceBefore", ValueType::Length(SPACING), Setter::ParagraphSpaceBefore, Constraint::None, true),
    writable("spaceAfter", ValueType::Length(SPACING), Setter::ParagraphSpaceAfter, Constraint::None, true),
    writable("lineSpacing", ValueType::Text, Setter::ParagraphLineSpacing, Constraint::NotEmpty, true),
    writable("lineRule", ValueType::Token(&LINE_RULE), Setter::ParagraphLineRule, Constraint::None, true),
    writable("spaceBeforeLines", ValueType::Int, Setter::ParagraphSpaceBeforeLines, Constraint::None, true),
    writable("spaceAfterLines", ValueType::Int, Setter::ParagraphSpaceAfterLines, Constraint::None, true),
    writable("spaceBeforeAuto", ValueType::Bool, Setter::ParagraphSpaceBeforeAuto, Constraint::None, true),
    writable("spaceAfterAuto", ValueType::Bool, Setter::ParagraphSpaceAfterAuto, Constraint::None, true),
    writable("firstLineIndent", ValueType::Length(SIGNED_POINTS), Setter::ParagraphFirstLineIndent, Constraint::None, true),
    writable("hangingIndent", ValueType::Length(SIGNED_POINTS), Setter::ParagraphHangingIndent, Constraint::None, true),
    writable("indent", ValueType::Length(SIGNED_POINTS), Setter::ParagraphIndent, Constraint::None, true),
    writable("rightIndent", ValueType::Length(SIGNED_POINTS), Setter::ParagraphRightIndent, Constraint::None, true),
    writable("firstLineChars", ValueType::Int, Setter::ParagraphFirstLineChars, Constraint::None, true),
    writable("hangingChars", ValueType::Int, Setter::ParagraphHangingChars, Constraint::None, true),
    writable("leftChars", ValueType::Int, Setter::ParagraphLeftChars, Constraint::None, true),
    writable("rightChars", ValueType::Int, Setter::ParagraphRightChars, Constraint::None, true),
    writable("keepNext", ValueType::Bool, Setter::ParagraphKeepNext, Constraint::None, true),
    writable("keepLines", ValueType::Bool, Setter::ParagraphKeepLines, Constraint::None, true),
    writable("pageBreakBefore", ValueType::Bool, Setter::ParagraphPageBreakBefore, Constraint::None, true),
    writable("widowControl", ValueType::Bool, Setter::ParagraphWidowControl, Constraint::None, true),
    writable("direction", ValueType::Token(&DIRECTION), Setter::ParagraphDirection, Constraint::None, true),
    writable("contextualSpacing", ValueType::Bool, Setter::ParagraphContextualSpacing, Constraint::None, true),
    writable("numId", ValueType::Text, Setter::ParagraphNumId, Constraint::NotEmpty, true),
    writable("numLevel", ValueType::Text, Setter::ParagraphNumLevel, Constraint::NotEmpty, true),
    // The numbering part answers the paragraph's list format, kind and
    // start (the kind and start are written too).
    crate::registry::Entry::read(PropSpec::new("numFmt", ValueType::Text)),
    // `add` creates or continues the list too.
    read_set_add("listStyle", ValueType::Text, Setter::ParagraphListStyle, Constraint::NotEmpty),
    read_set_add("start", ValueType::Int, Setter::ParagraphListStart, Constraint::Int { min: 0, max: 32_767 }),
    writable("outlineLvl", ValueType::Int, Setter::ParagraphOutlineLevel, Constraint::Int { min: 0, max: 9 }, true),
    writable("border.top", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Top), Constraint::NotEmpty, true),
    writable("border.left", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Left), Constraint::NotEmpty, true),
    writable("border.bottom", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Bottom), Constraint::NotEmpty, true),
    writable("border.right", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Right), Constraint::NotEmpty, true),
    writable("border.between", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Between), Constraint::NotEmpty, true),
    writable("border.bar", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Bar), Constraint::NotEmpty, true),
    writable("pbdr.top", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Top), Constraint::NotEmpty, true),
    writable("pbdr.left", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Left), Constraint::NotEmpty, true),
    writable("pbdr.bottom", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Bottom), Constraint::NotEmpty, true),
    writable("pbdr.right", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Right), Constraint::NotEmpty, true),
    writable("pbdr.between", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Between), Constraint::NotEmpty, true),
    writable("pbdr.bar", ValueType::Text, Setter::ParagraphBorder(ParagraphEdge::Bar), Constraint::NotEmpty, true),
    writable("shading", ValueType::Color(ColorContext::Word), Setter::ParagraphShadingFill, Constraint::None, true),
    writable("shading.foreground", ValueType::Color(ColorContext::Word), Setter::ParagraphShadingForeground, Constraint::None, true),
    writable("shd", ValueType::Text, Setter::ParagraphShading, Constraint::NotEmpty, true),
    writable("fill", ValueType::Color(ColorContext::Word), Setter::ParagraphShadingFill, Constraint::None, true),
    writable("shading.pattern", ValueType::Int, Setter::ParagraphShadingCode, Constraint::None, true),
    writable("shading.val", ValueType::Text, Setter::ParagraphShadingPattern, Constraint::None, true),
    writable("shading.fill", ValueType::Color(ColorContext::Word), Setter::ParagraphShadingFill, Constraint::None, true),
    writable("shading.color", ValueType::Color(ColorContext::Word), Setter::ParagraphShadingForeground, Constraint::None, true),
    writable("tabs", ValueType::List, Setter::ParagraphTabs, Constraint::None, true),
    writable("suppressLineNumbers", ValueType::Bool, Setter::ParagraphSuppressLineNumbers, Constraint::None, true),
    writable("suppressAutoHyphens", ValueType::Bool, Setter::ParagraphSuppressAutoHyphens, Constraint::None, true),
    writable("kinsoku", ValueType::Bool, Setter::ParagraphKinsoku, Constraint::None, true),
    writable("wordWrap", ValueType::Bool, Setter::ParagraphWordWrap, Constraint::None, true),
    writable("overflowPunct", ValueType::Bool, Setter::ParagraphOverflowPunct, Constraint::None, true),
    writable("topLinePunct", ValueType::Bool, Setter::ParagraphTopLinePunct, Constraint::None, true),
    writable("autoSpaceDE", ValueType::Bool, Setter::ParagraphAutoSpaceDE, Constraint::None, true),
    writable("autoSpaceDN", ValueType::Bool, Setter::ParagraphAutoSpaceDN, Constraint::None, true),
    writable("adjustRightInd", ValueType::Bool, Setter::ParagraphAdjustRightInd, Constraint::None, true),
    writable("snapToGrid", ValueType::Bool, Setter::ParagraphSnapToGrid, Constraint::None, true),
    writable("mirrorIndents", ValueType::Bool, Setter::ParagraphMirrorIndents, Constraint::None, true),
    writable("suppressOverlap", ValueType::Bool, Setter::ParagraphSuppressOverlap, Constraint::None, true),
    writable("textDirection", ValueType::Token(&TEXT_DIRECTION), Setter::ParagraphTextDirection, Constraint::None, true),
    writable("textAlignment", ValueType::Token(&TEXT_ALIGNMENT), Setter::ParagraphTextAlignment, Constraint::None, true),
    writable("textboxTightWrap", ValueType::Token(&TEXTBOX_TIGHT_WRAP), Setter::ParagraphTextboxTightWrap, Constraint::None, true),
    // Formats all runs, and reads what all runs have in common.
    writable("font.latin", ValueType::Text, Setter::RunFontLatin, Constraint::NotEmpty, true),
    writable("font.ea", ValueType::Text, Setter::RunFontEastAsia, Constraint::NotEmpty, true),
    writable("font.cs", ValueType::Text, Setter::RunFontComplexScript, Constraint::NotEmpty, true),
    writable("font.asciiTheme", ValueType::Token(&THEME_FONT), Setter::RunFontAsciiTheme, Constraint::None, true),
    writable("font.hAnsiTheme", ValueType::Token(&THEME_FONT), Setter::RunFontHAnsiTheme, Constraint::None, true),
    writable("font.eaTheme", ValueType::Token(&THEME_FONT), Setter::RunFontEastAsiaTheme, Constraint::None, true),
    writable("font.csTheme", ValueType::Token(&THEME_FONT), Setter::RunFontComplexScriptTheme, Constraint::None, true),
    writable("size.cs", ValueType::Length(LengthSpec::FONT_SIZE), Setter::RunSizeComplexScript, Constraint::None, true),
    writable("bold.cs", ValueType::Bool, Setter::RunBoldComplexScript, Constraint::None, true),
    writable("italic.cs", ValueType::Bool, Setter::RunItalicComplexScript, Constraint::None, true),
    writable("underline.color", ValueType::Color(ColorContext::Word), Setter::RunUnderlineColor, Constraint::None, true),
    writable("rStyle", ValueType::Text, Setter::RunStyle, Constraint::NotEmpty, true),
    writable("markRPr.rtl", ValueType::Bool, Setter::ParagraphMarkRtl, Constraint::None, true),
    writable("markRPr.kern", ValueType::Int, Setter::ParagraphMarkKern, Constraint::Int { min: 0, max: character::MAX_KERN }, true),
    mark!("bold"),
    mark!("italic"),
    mark!("strike"),
    mark!("rStyle"),
    mark!("underline"),
    mark!("size"),
    mark!("color"),
    mark!("highlight"),
    mark!("font.latin"),
    mark!("font.ea"),
    mark!("font.cs"),
    mark!("font.hint"),
    mark!("font.asciiTheme"),
    mark!("font.hAnsiTheme"),
    mark!("font.eaTheme"),
    mark!("font.csTheme"),
    mark!("charSpacing"),
    mark!("size.cs"),
    mark!("bold.cs"),
    mark!("italic.cs"),
    mark!("font.ascii"),
    mark!("font.hAnsi"),
    mark!("lang.latin"),
    mark!("lang.ea"),
    mark!("lang.cs"),
    writable("framePr.w", ValueType::Int, Setter::ParagraphFrame(Frame::Width), Constraint::Int { min: 0, max: 31_680 }, true),
    writable("framePr.h", ValueType::Int, Setter::ParagraphFrame(Frame::Height), Constraint::Int { min: 0, max: 31_680 }, true),
    writable("framePr.x", ValueType::Int, Setter::ParagraphFrame(Frame::X), Constraint::Int { min: -31_680, max: 31_680 }, true),
    writable("framePr.y", ValueType::Int, Setter::ParagraphFrame(Frame::Y), Constraint::Int { min: -31_680, max: 31_680 }, true),
    writable("framePr.hSpace", ValueType::Int, Setter::ParagraphFrame(Frame::HSpace), Constraint::Int { min: 0, max: 31_680 }, true),
    writable("framePr.vSpace", ValueType::Int, Setter::ParagraphFrame(Frame::VSpace), Constraint::Int { min: 0, max: 31_680 }, true),
    writable("framePr.hAnchor", ValueType::Token(&frame::ANCHOR), Setter::ParagraphFrame(Frame::HAnchor), Constraint::None, true),
    writable("framePr.vAnchor", ValueType::Token(&frame::ANCHOR), Setter::ParagraphFrame(Frame::VAnchor), Constraint::None, true),
    writable("framePr.wrap", ValueType::Token(&frame::WRAP), Setter::ParagraphFrame(Frame::Wrap), Constraint::None, true),
    writable("framePr.dropCap", ValueType::Token(&frame::DROP_CAP), Setter::ParagraphFrame(Frame::DropCap), Constraint::None, true),
    writable("framePr.lines", ValueType::Int, Setter::ParagraphFrame(Frame::Lines), Constraint::Int { min: 1, max: 10 }, true),
    write_only("text", ValueType::Text, Setter::ParagraphText),
    // Character properties seed the initial run on add. The settable
    // subset formats all runs without changing the paragraph read view.
    write_set_add("font", ValueType::Text, Setter::Character(C::Font), Constraint::NotEmpty),
    add_only_run("rtl", ValueType::Bool, Setter::Character(C::Rtl), Constraint::None),
    add_only_run("vertAlign", ValueType::Token(&character::ALIGN), Setter::Character(C::Vertical), Constraint::None),
    add_only_run("font.ascii", ValueType::Text, Setter::RunFontAscii, Constraint::NotEmpty),
    add_only_run("font.hAnsi", ValueType::Text, Setter::RunFontHAnsi, Constraint::NotEmpty),
    add_only_run("font.hint", ValueType::Token(&FONT_HINT), Setter::RunFontHint, Constraint::None),
    add_only_run("lang.latin", ValueType::Text, Setter::RunLanguageLatin, Constraint::NotEmpty),
    add_only_run("lang.ea", ValueType::Text, Setter::RunLanguageEastAsia, Constraint::NotEmpty),
    add_only_run("lang.cs", ValueType::Text, Setter::RunLanguageComplexScript, Constraint::NotEmpty),
    write_set_add("size", ValueType::Length(LengthSpec::FONT_SIZE), Setter::RunSize, Constraint::None),
    write_set_add("bold", ValueType::Bool, Setter::RunBold, Constraint::None),
    write_set_add("italic", ValueType::Bool, Setter::RunItalic, Constraint::None),
    write_set_add("color", ValueType::Color(ColorContext::Word), Setter::RunColor, Constraint::None),
    write_set_add("underline", ValueType::Token(&UNDERLINE), Setter::RunUnderline, Constraint::None),
    write_set_add("strike", ValueType::Bool, Setter::RunStrike, Constraint::None),
    write_set_add("highlight", ValueType::Token(&HIGHLIGHT), Setter::RunHighlight, Constraint::None),
    add_only_run("caps", ValueType::Bool, Setter::RunCaps, Constraint::None),
    add_only_run("smallcaps", ValueType::Bool, Setter::RunSmallCaps, Constraint::None),
    add_only_run("dstrike", ValueType::Bool, Setter::RunDoubleStrike, Constraint::None),
    add_only_run("vanish", ValueType::Bool, Setter::RunVanish, Constraint::None),
    add_only_run("outline", ValueType::Bool, Setter::RunOutline, Constraint::None),
    add_only_run("shadow", ValueType::Bool, Setter::RunShadow, Constraint::None),
    add_only_run("emboss", ValueType::Bool, Setter::RunEmboss, Constraint::None),
    add_only_run("imprint", ValueType::Bool, Setter::RunImprint, Constraint::None),
    add_only_run("noproof", ValueType::Bool, Setter::RunNoProof, Constraint::None),
    add_only_run("superscript", ValueType::Bool, Setter::RunSuperscript, Constraint::None),
    add_only_run("subscript", ValueType::Bool, Setter::RunSubscript, Constraint::None),
    add_only_run("position", ValueType::Length(SIGNED_POINTS), Setter::RunPosition, Constraint::None),
    add_only_run("charSpacing", ValueType::Length(SIGNED_POINTS), Setter::RunCharacterSpacing, Constraint::None),
    write_set_add("textOutline", ValueType::Text, Setter::Character(C::Effect(EffectKind::TextOutline)), Constraint::NotEmpty),
    write_set_add("textFill", ValueType::Text, Setter::Character(C::Effect(EffectKind::TextFill)), Constraint::NotEmpty),
    write_set_add("w14shadow", ValueType::Text, Setter::Character(C::Effect(EffectKind::Shadow)), Constraint::NotEmpty),
    write_set_add("w14glow", ValueType::Text, Setter::Character(C::Effect(EffectKind::Glow)), Constraint::NotEmpty),
    write_set_add("w14reflection", ValueType::Text, Setter::Character(C::Effect(EffectKind::Reflection)), Constraint::NotEmpty),
    add_only("revision.author", ValueType::Text, Setter::Insertion(0), Constraint::Chars { max: 255 }),
    add_only("revision.date", ValueType::Text, Setter::Insertion(1), Constraint::None),
    add_only("revision.id", ValueType::Int, Setter::Insertion(2), Constraint::Int { min: 0, max: i32::MAX as i64 }),
    add_only("revision.type", ValueType::Token(&INSERTION), Setter::Insertion(3), Constraint::None),
    ]);

// Keep the empty mark alias outside the write registry. Paragraph add
// already accepts kern through the initial run's registry.
pub(super) const PARAGRAPH_LOCAL: &[PropSpec] =
    &super::effective::keys::append::<{ PARAGRAPH_REGISTRY.readable().len() + 1 }>(
        &PARAGRAPH_REGISTRY.readable(),
        &[PropSpec::new("kern", ValueType::Int)],
    );
pub(crate) const PARAGRAPH_PROPS: &[PropSpec] = super::effective::keys::PARAGRAPH
    .split_at(PARAGRAPH_LOCAL.len())
    .0;
pub(crate) const RUN_PROPS: &[PropSpec] = super::effective::keys::RUN.split_at(RUN_LOCAL.len()).0;

// `RunToNode` (with `ReadComplexScriptRunFormatting`), in its order.
crate::registry::registry! {
    pub(crate) RUN_LOCAL, RUN_REGISTRY: Setter {
    writable("font.latin", ValueType::Text, Setter::RunFontLatin, Constraint::NotEmpty, true),
    writable("font.ascii", ValueType::Text, Setter::RunFontAscii, Constraint::NotEmpty, true),
    writable("font.hAnsi", ValueType::Text, Setter::RunFontHAnsi, Constraint::NotEmpty, true),
    writable("font.ea", ValueType::Text, Setter::RunFontEastAsia, Constraint::NotEmpty, true),
    writable("font.asciiTheme", ValueType::Token(&THEME_FONT), Setter::RunFontAsciiTheme, Constraint::None, true),
    writable("font.hAnsiTheme", ValueType::Token(&THEME_FONT), Setter::RunFontHAnsiTheme, Constraint::None, true),
    writable("font.eaTheme", ValueType::Token(&THEME_FONT), Setter::RunFontEastAsiaTheme, Constraint::None, true),
    writable("font.csTheme", ValueType::Token(&THEME_FONT), Setter::RunFontComplexScriptTheme, Constraint::None, true),
    writable("font.hint", ValueType::Token(&FONT_HINT), Setter::RunFontHint, Constraint::None, true),
    writable("lang.latin", ValueType::Text, Setter::RunLanguageLatin, Constraint::NotEmpty, true),
    writable("lang.ea", ValueType::Text, Setter::RunLanguageEastAsia, Constraint::NotEmpty, true),
    writable("lang.cs", ValueType::Text, Setter::RunLanguageComplexScript, Constraint::NotEmpty, true),
    writable("size", ValueType::Length(LengthSpec::FONT_SIZE), Setter::RunSize, Constraint::None, true),
    writable("bold", ValueType::Bool, Setter::RunBold, Constraint::None, true),
    writable("italic", ValueType::Bool, Setter::RunItalic, Constraint::None, true),
    writable("font.cs", ValueType::Text, Setter::RunFontComplexScript, Constraint::NotEmpty, true),
    writable("size.cs", ValueType::Length(LengthSpec::FONT_SIZE), Setter::RunSizeComplexScript, Constraint::None, true),
    writable("bold.cs", ValueType::Bool, Setter::RunBoldComplexScript, Constraint::None, true),
    writable("italic.cs", ValueType::Bool, Setter::RunItalicComplexScript, Constraint::None, true),
    writable("color", ValueType::Color(ColorContext::Word), Setter::RunColor, Constraint::None, true),
    writable("underline", ValueType::Token(&UNDERLINE), Setter::RunUnderline, Constraint::None, true),
    writable("underline.color", ValueType::Color(ColorContext::Word), Setter::RunUnderlineColor, Constraint::None, true),
    writable("strike", ValueType::Bool, Setter::RunStrike, Constraint::None, true),
    writable("highlight", ValueType::Token(&HIGHLIGHT), Setter::RunHighlight, Constraint::None, true),
    writable("caps", ValueType::Bool, Setter::RunCaps, Constraint::None, true),
    writable("smallcaps", ValueType::Bool, Setter::RunSmallCaps, Constraint::None, true),
    writable("dstrike", ValueType::Bool, Setter::RunDoubleStrike, Constraint::None, true),
    writable("vanish", ValueType::Bool, Setter::RunVanish, Constraint::None, true),
    writable("outline", ValueType::Bool, Setter::RunOutline, Constraint::None, true),
    writable("shadow", ValueType::Bool, Setter::RunShadow, Constraint::None, true),
    writable("emboss", ValueType::Bool, Setter::RunEmboss, Constraint::None, true),
    writable("imprint", ValueType::Bool, Setter::RunImprint, Constraint::None, true),
    writable("noproof", ValueType::Bool, Setter::RunNoProof, Constraint::None, true),
    writable("direction", ValueType::Token(&DIRECTION), Setter::RunDirection, Constraint::None, true),
    writable("superscript", ValueType::Bool, Setter::RunSuperscript, Constraint::None, true),
    writable("subscript", ValueType::Bool, Setter::RunSubscript, Constraint::None, true),
    writable("position", ValueType::Length(SIGNED_POINTS), Setter::RunPosition, Constraint::None, true),
    writable("charSpacing", ValueType::Length(SIGNED_POINTS), Setter::RunCharacterSpacing, Constraint::None, true),
    writable("rStyle", ValueType::Text, Setter::RunStyle, Constraint::NotEmpty, true),
    write_set_add("font", ValueType::Text, Setter::Character(C::Font), Constraint::NotEmpty),
    writable("rtl", ValueType::Bool, Setter::Character(C::Rtl), Constraint::None, true),
    writable("vertAlign", ValueType::Token(&character::ALIGN), Setter::Character(C::Vertical), Constraint::None, true),
    writable("kern", ValueType::Int, Setter::Character(C::Kern), Constraint::Int { min: 0, max: character::MAX_KERN }, true),
    writable("fill", ValueType::Color(ColorContext::Word), Setter::Character(C::Fill), Constraint::None, true),
    writable("shading", ValueType::Text, Setter::Character(C::Shading), Constraint::NotEmpty, true),
    writable("em", ValueType::Token(&character::EMPHASIS), Setter::Character(C::Emphasis), Constraint::None, true),
    writable("bdr", ValueType::Text, Setter::Character(C::Border), Constraint::NotEmpty, true),
    writable("specVanish", ValueType::Bool, Setter::Character(C::SpecialVanish), Constraint::None, true),
    writable("snapToGrid", ValueType::Bool, Setter::Character(C::Grid), Constraint::None, true),
    writable("textOutline", ValueType::Text, Setter::Character(C::Effect(EffectKind::TextOutline)), Constraint::NotEmpty, true),
    writable("textFill", ValueType::Text, Setter::Character(C::Effect(EffectKind::TextFill)), Constraint::NotEmpty, true),
    writable("w14shadow", ValueType::Text, Setter::Character(C::Effect(EffectKind::Shadow)), Constraint::NotEmpty, true),
    writable("w14glow", ValueType::Text, Setter::Character(C::Effect(EffectKind::Glow)), Constraint::NotEmpty, true),
    writable("w14reflection", ValueType::Text, Setter::Character(C::Effect(EffectKind::Reflection)), Constraint::NotEmpty, true),
    crate::registry::Entry::read(PropSpec::new("shading.val", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("shading.fill", ValueType::Color(ColorContext::Word))),
    crate::registry::Entry::read(PropSpec::new("shading.color", ValueType::Color(ColorContext::Word))),
    write_only("text", ValueType::Text, Setter::RunText),
    add_only("revision.author", ValueType::Text, Setter::Insertion(0), Constraint::Chars { max: 255 }),
    add_only("revision.date", ValueType::Text, Setter::Insertion(1), Constraint::None),
    add_only("revision.id", ValueType::Int, Setter::Insertion(2), Constraint::Int { min: 0, max: i32::MAX as i64 }),
    add_only("revision.type", ValueType::Token(&INSERTION), Setter::Insertion(3), Constraint::None),
    } aliases { "shd" => "shading" }
}

// `HyperlinkToNode`, in its order: the link's attributes, then the
// formatting of its first run that holds text.
crate::registry::registry! {
    pub(crate) HYPERLINK_PROPS, HYPERLINK_REGISTRY: Setter {
    crate::registry::Entry {
        spec: PropSpec::new("url", ValueType::Text),
        access: crate::registry::Access::SetAndAdd(Setter::HyperlinkUrl),
        constraint: Constraint::NotEmpty,
        clear: false,
    },
    read_add("anchor", ValueType::Text, Setter::HyperlinkAnchor, Constraint::NotEmpty),
    crate::registry::Entry::read(PropSpec::new("docLocation", ValueType::Text)),
    // The screen tip is written by add and set; `null` removes it.
    writable("tooltip", ValueType::Text, Setter::HyperlinkTooltip, Constraint::None, true),
    crate::registry::Entry::read(PropSpec::new("tgtFrame", ValueType::Text)),
    read_add("font", ValueType::Text, Setter::RunFontLatin, Constraint::NotEmpty),
    crate::registry::Entry::read(PropSpec::new("font.cs", ValueType::Text)),
    read_add("size", ValueType::Length(LengthSpec::FONT_SIZE), Setter::RunSize, Constraint::None),
    read_add("bold", ValueType::Bool, Setter::RunBold, Constraint::None),
    read_add("italic", ValueType::Bool, Setter::RunItalic, Constraint::None),
    read_add("color", ValueType::Color(ColorContext::Word), Setter::RunColor, Constraint::None),
    read_add("underline", ValueType::Token(&UNDERLINE), Setter::RunUnderline, Constraint::None),
    crate::registry::Entry::read(PropSpec::new("underline.color", ValueType::Color(ColorContext::Word))),
    crate::registry::Entry::read(PropSpec::new("strike", ValueType::Bool)),
    crate::registry::Entry::read(PropSpec::new("highlight", ValueType::Token(&HIGHLIGHT))),
    read_add("rStyle", ValueType::Text, Setter::RunStyle, Constraint::NotEmpty),
    write_only("text", ValueType::Text, Setter::HyperlinkText),
    }
}

// `TableToNode`, in its order. `cols` and `rows` are strings there;
// `width` is a string (`"5000"`, `"50%"`, `"auto"`) and `indent` a number
// of twips or a percentage string.
#[rustfmt::skip]
pub(crate) static TABLE_REGISTRY: crate::registry::Table<Setter, 34, 10> = crate::registry::Table::new([
    read_add("cols", ValueType::Text, Setter::TableColumns, Constraint::NotEmpty),
    read_add("rows", ValueType::Text, Setter::TableRows, Constraint::NotEmpty),
    // The style is set too.
    writable("style", ValueType::Text, Setter::TableStyle, Constraint::NotEmpty, false),
    read_set_add("rowBandSize", ValueType::Int, Setter::TableLayout(LayoutKey::RowBandSize), Constraint::Int { min: 0, max: u32::MAX as i64 }),
    read_set_add("colBandSize", ValueType::Int, Setter::TableLayout(LayoutKey::ColumnBandSize), Constraint::Int { min: 0, max: u32::MAX as i64 }),
    read_set_add("width", ValueType::Text, Setter::TableLayout(LayoutKey::Width), Constraint::NotEmpty),
    read_set_add("align", ValueType::Token(&TABLE_ALIGN), Setter::TableLayout(LayoutKey::Align), Constraint::None),
    read_set_add("indent", ValueType::Text, Setter::TableLayout(LayoutKey::Indent), Constraint::NotEmpty),
    read_set_add("cellSpacing", ValueType::Int, Setter::TableLayout(LayoutKey::CellSpacing), Constraint::Int { min: 0, max: i64::MAX }),
    read_set_add("layout", ValueType::Token(&TABLE_LAYOUT), Setter::TableLayout(LayoutKey::Layout), Constraint::None),
    read_set_add("tblLook", ValueType::Text, Setter::TableLayout(LayoutKey::Look), Constraint::NotEmpty),
    read_set_add("direction", ValueType::Token(&DIRECTION), Setter::TableLayout(LayoutKey::Direction), Constraint::None),
    read_set_add("padding.top", ValueType::Int, Setter::TableLayout(LayoutKey::Top), Constraint::None),
    read_set_add("padding.bottom", ValueType::Int, Setter::TableLayout(LayoutKey::Bottom), Constraint::None),
    read_set_add("padding.left", ValueType::Int, Setter::TableLayout(LayoutKey::Left), Constraint::None),
    read_set_add("padding.right", ValueType::Int, Setter::TableLayout(LayoutKey::Right), Constraint::None),
    read_set_add("firstRow", ValueType::Bool, Setter::TableLayout(LayoutKey::Flag(0)), Constraint::None),
    read_set_add("lastRow", ValueType::Bool, Setter::TableLayout(LayoutKey::Flag(1)), Constraint::None),
    read_set_add("firstCol", ValueType::Bool, Setter::TableLayout(LayoutKey::Flag(2)), Constraint::None),
    read_set_add("lastCol", ValueType::Bool, Setter::TableLayout(LayoutKey::Flag(3)), Constraint::None),
    read_set_add("bandedRows", ValueType::Bool, Setter::TableLayout(LayoutKey::Flag(4)), Constraint::None),
    read_set_add("bandedCols", ValueType::Bool, Setter::TableLayout(LayoutKey::Flag(5)), Constraint::None),
    read_set_add("caption", ValueType::Text, Setter::TableLayout(LayoutKey::Caption), Constraint::NotEmpty),
    read_set_add("description", ValueType::Text, Setter::TableLayout(LayoutKey::Description), Constraint::NotEmpty),
    read_add("colWidths", ValueType::Text, Setter::TableColumnWidths, Constraint::NotEmpty),
    add_only("data", ValueType::Text, Setter::TableData, Constraint::None),
    // `ApplyTableBorders`, `STYLE;SIZE;COLOR[;SPACE]`.
    write_set_add("border.all", ValueType::Text, Setter::TableBorderAll, Constraint::NotEmpty),
    write_set_add("border.top", ValueType::Text, Setter::TableBorderTop, Constraint::NotEmpty),
    write_set_add("border.bottom", ValueType::Text, Setter::TableBorderBottom, Constraint::NotEmpty),
    write_set_add("border.left", ValueType::Text, Setter::TableBorderLeft, Constraint::NotEmpty),
    write_set_add("border.right", ValueType::Text, Setter::TableBorderRight, Constraint::NotEmpty),
    write_set_add("border.horizontal", ValueType::Text, Setter::TableBorderHorizontal, Constraint::NotEmpty),
    write_set_add("border.vertical", ValueType::Text, Setter::TableBorderVertical, Constraint::NotEmpty),

    crate::registry::Entry { clear: false, ..write_only("padding", ValueType::Int, Setter::TableLayout(LayoutKey::Padding)) },
], [
    crate::registry::Alias { name: "tblLook.firstRow", entry: 16 },
    crate::registry::Alias { name: "tblLook.lastRow", entry: 17 },
    crate::registry::Alias { name: "firstColumn", entry: 18 },
    crate::registry::Alias { name: "tblLook.firstColumn", entry: 18 },
    crate::registry::Alias { name: "lastColumn", entry: 19 },
    crate::registry::Alias { name: "tblLook.lastColumn", entry: 19 },
    crate::registry::Alias { name: "bandRow", entry: 20 },
    crate::registry::Alias { name: "tblLook.bandRow", entry: 20 },
    crate::registry::Alias { name: "bandCol", entry: 21 },
    crate::registry::Alias { name: "tblLook.bandCol", entry: 21 },
]);
pub(crate) static TABLE_PROPS: &[PropSpec] = &TABLE_REGISTRY.readable();

// `ReadRowProps`, in its order. Heights and widths are strings with a
// `dxa` unit there, grid counts strings.
#[rustfmt::skip]
pub(crate) static ROW_REGISTRY: crate::registry::Table<Setter, 15, 0> = crate::registry::Table::new([
    read_set_add("height", ValueType::Text, Setter::RowHeight, Constraint::NotEmpty),
    crate::registry::Entry::read(PropSpec::new("height.rule", ValueType::Token(&HEIGHT_RULE))),
    read_set_add("header", ValueType::Bool, Setter::RowHeader, Constraint::None),
    read_set_add("cantSplit", ValueType::Bool, Setter::RowCantSplit, Constraint::None),
    read_set("hidden", ValueType::Bool, Setter::RowHidden, Constraint::None),
    crate::registry::Entry::read(PropSpec::new("rowAlign", ValueType::Token(&TABLE_ALIGN))),
    read_set_add("gridBefore", ValueType::Text, Setter::RowGridBefore, Constraint::NotEmpty),
    read_set_add("wBefore", ValueType::Text, Setter::RowWidthBefore, Constraint::NotEmpty),
    read_set_add("gridAfter", ValueType::Text, Setter::RowGridAfter, Constraint::NotEmpty),
    read_set_add("wAfter", ValueType::Text, Setter::RowWidthAfter, Constraint::NotEmpty),
    read_set("cellSpacing", ValueType::Int, Setter::RowCellSpacing, Constraint::Int { min: 0, max: i64::MAX }),
    read_set("cnfStyle",ValueType::Text,Setter::ConditionalStyle,Constraint::NotEmpty),
    add_only("cols", ValueType::Int, Setter::RowColumns, Constraint::Int { min: 1, max: 4096 }),
    write_set_add("height.exact", ValueType::Text, Setter::RowHeightExact, Constraint::NotEmpty),
    write_set_add("height.atLeast", ValueType::Text, Setter::RowHeightAtLeast, Constraint::NotEmpty),
], []);
pub(crate) static ROW_PROPS: &[PropSpec] = &ROW_REGISTRY.readable();

// A table grid column, after OfficeCLI's virtual `column`
// element: `width` (twips) and `text` seed a new column; Litchi also reads
// and sets the width (the `w:gridCol`).
crate::registry::registry! {
    pub(crate) COLUMN_PROPS, COLUMN_REGISTRY: Setter {
    read_set_add("width", ValueType::Text, Setter::ColumnWidth, Constraint::NotEmpty),
    add_only("text", ValueType::Text, Setter::ColumnText, Constraint::None),
    }
}

const fn cell_set(
    name: &'static str,
    ty: ValueType,
    setter: Setter,
    constraint: Constraint,
) -> crate::registry::Entry<Setter> {
    crate::registry::Entry {
        clear: true,
        ..read_set(name, ty, setter, constraint)
    }
}

#[rustfmt::skip]
pub(crate) static CELL_REGISTRY: crate::registry::Table<Setter, 41, 2> = crate::registry::Table::new([
    read_set_add("width", ValueType::Text, Setter::TableLayout(LayoutKey::CellWidth), Constraint::NotEmpty),
    read_set("valign", ValueType::Token(&VALIGN), Setter::TableLayout(LayoutKey::VerticalAlign), Constraint::None),
    read_set("vmerge", ValueType::Token(&MERGE),Setter::CellVerticalMerge,Constraint::None),
    read_set("hmerge", ValueType::Token(&MERGE),Setter::CellHorizontalMerge,Constraint::None),
    cell_set("colspan", ValueType::Int, Setter::CellSpan, Constraint::Int { min: 1, max: 4096 }),
    read_set("padding.top", ValueType::Int, Setter::TableLayout(LayoutKey::Top), Constraint::None),
    read_set("padding.bottom", ValueType::Int, Setter::TableLayout(LayoutKey::Bottom), Constraint::None),
    read_set("padding.left", ValueType::Int, Setter::TableLayout(LayoutKey::Left), Constraint::None),
    read_set("padding.right", ValueType::Int, Setter::TableLayout(LayoutKey::Right), Constraint::None),
    read_set("textDirection", ValueType::Token(&TEXT_DIRECTION), Setter::TableLayout(LayoutKey::TextDirection), Constraint::None),
    writable("nowrap", ValueType::Bool, Setter::CellNoWrap, Constraint::None, true),
    writable("hideMark", ValueType::Bool, Setter::CellHideMark, Constraint::None, true),
    writable("tcFitText", ValueType::Bool, Setter::CellFit, Constraint::None, true),
    writable("fill", ValueType::Color(ColorContext::Word), Setter::ParagraphShadingFill, Constraint::None, true),
    crate::registry::Entry::read(PropSpec::new("shading.val", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("shading.color", ValueType::Color(ColorContext::Word))),
    writable("border.all", ValueType::Text, Setter::TableBorderAll, Constraint::NotEmpty, true),
    cell_set("border.top", ValueType::Text, Setter::TableBorderTop, Constraint::NotEmpty),
    cell_set("border.left", ValueType::Text, Setter::TableBorderLeft, Constraint::NotEmpty),
    cell_set("border.bottom", ValueType::Text, Setter::TableBorderBottom, Constraint::NotEmpty),
    cell_set("border.right", ValueType::Text, Setter::TableBorderRight, Constraint::NotEmpty),
    writable("border.tl2br", ValueType::Text, Setter::CellTlBr, Constraint::NotEmpty, true),
    writable("border.tr2bl", ValueType::Text, Setter::CellTrBl, Constraint::NotEmpty, true),
    write_set("fitText", ValueType::Bool, Setter::CellFitRuns, Constraint::None),
    read_set("cnfStyle",ValueType::Text,Setter::ConditionalStyle,Constraint::NotEmpty),
    cell_set("align", ValueType::Token(&ALIGN), Setter::ParagraphAlign, Constraint::None),
    writable("direction", ValueType::Token(&DIRECTION), Setter::ParagraphDirection, Constraint::None, true),
    cell_set("font", ValueType::Text, Setter::RunFontLatin, Constraint::NotEmpty),
    cell_set("size", ValueType::Length(LengthSpec::FONT_SIZE), Setter::RunSize, Constraint::None),
    cell_set("bold", ValueType::Bool, Setter::RunBold, Constraint::None),
    cell_set("italic", ValueType::Bool, Setter::RunItalic, Constraint::None),
    cell_set("underline", ValueType::Token(&UNDERLINE), Setter::RunUnderline, Constraint::None),
    cell_set("strike", ValueType::Bool, Setter::RunStrike, Constraint::None),
    cell_set("color", ValueType::Color(ColorContext::Word), Setter::RunColor, Constraint::None),
    cell_set("highlight", ValueType::Token(&HIGHLIGHT), Setter::RunHighlight, Constraint::None),
    write_set("textOutline", ValueType::Text, Setter::Character(C::Effect(EffectKind::TextOutline)), Constraint::NotEmpty),
    write_set("textFill", ValueType::Text, Setter::Character(C::Effect(EffectKind::TextFill)), Constraint::NotEmpty),
    write_set("w14shadow", ValueType::Text, Setter::Character(C::Effect(EffectKind::Shadow)), Constraint::NotEmpty),
    write_set("w14glow", ValueType::Text, Setter::Character(C::Effect(EffectKind::Glow)), Constraint::NotEmpty),
    write_set("w14reflection", ValueType::Text, Setter::Character(C::Effect(EffectKind::Reflection)), Constraint::NotEmpty),
    write_only("text", ValueType::Text, Setter::CellText),
], [
    crate::registry::Alias { name: "shd", entry: 13 },
    crate::registry::Alias { name: "shading", entry: 13 },
]);

pub(crate) static CELL_PROPS: &[PropSpec] = &CELL_REGISTRY.readable();

const fn crop_side(name: &'static str, index: u8) -> crate::registry::Entry<Setter> {
    let mut entry = write_only(name, ValueType::Text, Setter::PictureCrop(Some(index)));
    entry.clear = false;
    entry
}

/// Inline and anchored pictures share extent, crop and image properties.
#[rustfmt::skip]
pub(crate) static PICTURE_REGISTRY: crate::registry::Table<Setter, 31, 5> =
    crate::registry::Table::new(
        [
            writable(
                "width",
                ValueType::Length(LengthSpec::EXTENT),
                Setter::PictureWidth,
                Constraint::None,
                false,
            ),
            writable(
                "height",
                ValueType::Length(LengthSpec::EXTENT),
                Setter::PictureHeight,
                Constraint::None,
                false,
            ),
            writable(
                "alt",
                ValueType::Text,
                Setter::PictureAlt,
                Constraint::None,
                false,
            ),
            writable(
                "name",
                ValueType::Text,
                Setter::PictureName,
                Constraint::NotEmpty,
                false,
            ),
            crate::registry::Entry::read(PropSpec::new("relId", ValueType::Text)),
            {
                let mut spec = PropSpec::new("src", ValueType::Text);
                spec.access.get = false;
                crate::registry::Entry {
                    spec,
                    access: crate::registry::Access::SetAndAdd(Setter::PictureSrc),
                    constraint: Constraint::NotEmpty,
                    clear: false,
                }
            },
            crate::registry::Entry::read(PropSpec::new("floating", ValueType::Bool)),
            read_set_add("wrap", ValueType::Text, Setter::PictureWrap, Constraint::None),
            read_set_add("hPosition", ValueType::Length(SIGNED_POINTS), Setter::PictureOffset(true), Constraint::None),
            read_set_add("vPosition", ValueType::Length(SIGNED_POINTS), Setter::PictureOffset(false), Constraint::None),
            crate::registry::Entry::read(PropSpec::new("anchor.x", ValueType::Length(SIGNED_POINTS))),
            crate::registry::Entry::read(PropSpec::new("anchor.y", ValueType::Length(SIGNED_POINTS))),
            read_set_add("hRelative", ValueType::Text, Setter::PictureRelative(true), Constraint::None),
            read_set_add("vRelative", ValueType::Text, Setter::PictureRelative(false), Constraint::None),
            read_add("hAlign", ValueType::Text, Setter::PictureAlign(true), Constraint::None),
            read_add("vAlign", ValueType::Text, Setter::PictureAlign(false), Constraint::None),
            read_set_add("behindText", ValueType::Bool, Setter::PictureBehind, Constraint::None),
            read_add("relativeHeight", ValueType::Int, Setter::PictureStack, Constraint::Int { min: 0, max: u32::MAX as i64 }),
            read_set_add("crop", ValueType::Text, Setter::PictureCrop(None), Constraint::None),
            read_add("anchor", ValueType::Bool, Setter::PictureAnchor, Constraint::None),
            crop_side("cropLeft", 0),
            crop_side("cropTop", 1),
            crop_side("cropRight", 2),
            crop_side("cropBottom", 3),
            read_set_add("decorative", ValueType::Bool, Setter::PictureDecorative, Constraint::None),
            read_add("link", ValueType::Text, Setter::PictureLink, Constraint::NotEmpty),
            add_only("effectExtent", ValueType::Text, Setter::PictureEffectExtent, Constraint::NotEmpty),
            add_only("fallback", ValueType::Text, Setter::PictureFallback, Constraint::NotEmpty),
            crate::registry::Entry::read(PropSpec::new("id", ValueType::Int)),
            crate::registry::Entry::read(PropSpec::new("contentType", ValueType::Text)),
            crate::registry::Entry::read(PropSpec::new("fileSize", ValueType::Int)),
        ],
        [
            crate::registry::Alias {
                name: "w",
                entry: 0,
            },
            crate::registry::Alias {
                name: "h",
                entry: 1,
            },
            crate::registry::Alias {
                name: "altText",
                entry: 2,
            },
            crate::registry::Alias {
                name: "description",
                entry: 2,
            },
            crate::registry::Alias {
                name: "path",
                entry: 5,
            },
        ],
    );

/// The picture element's properties.
pub(crate) static PICTURE_PROPS: &[PropSpec] = &PICTURE_REGISTRY.readable();

// A comment of the comments part: its identity, author and
// text; `text` and the author's details seed a new comment and are set.
// After OfficeCLI's comment schema: the
// anchor's path (`anchoredTo`), the resolved state (`done`, alias
// `resolved`; set too) and the reply parent (`parentId`, the parent's
// comment id) from `commentsExtended`, and the anchor controls `runStart`
// and `range` on add.
pub(crate) const COMMENT_REGISTRY: crate::registry::Table<Setter, 10, 1> =
    crate::registry::Table::new(
        [
            crate::registry::Entry::read(PropSpec::new("id", ValueType::Int)),
            writable(
                "author",
                ValueType::Text,
                Setter::CommentAuthor,
                Constraint::NotEmpty,
                false,
            ),
            writable(
                "initials",
                ValueType::Text,
                Setter::CommentInitials,
                Constraint::NotEmpty,
                false,
            ),
            writable(
                "date",
                ValueType::Text,
                Setter::CommentDate,
                Constraint::NotEmpty,
                false,
            ),
            writable(
                "text",
                ValueType::Text,
                Setter::CommentText,
                Constraint::None,
                false,
            ),
            crate::registry::Entry::read(PropSpec::new("anchoredTo", ValueType::Text)),
            writable(
                "done",
                ValueType::Bool,
                Setter::CommentDone,
                Constraint::None,
                false,
            ),
            read_add(
                "parentId",
                ValueType::Int,
                Setter::CommentParent,
                Constraint::Int {
                    min: 0,
                    max: u32::MAX as i64,
                },
            ),
            add_only(
                "runStart",
                ValueType::Int,
                Setter::CommentRunStart,
                Constraint::Int {
                    min: 0,
                    max: 1 << 20,
                },
            ),
            add_only(
                "range",
                ValueType::Bool,
                Setter::CommentRange,
                Constraint::None,
            ),
        ],
        [crate::registry::Alias {
            name: "resolved",
            entry: 6,
        }],
    );

/// The comment element's properties.
pub(crate) const COMMENT_PROPS: &[PropSpec] = &COMMENT_REGISTRY.readable();

/// An equation's `mode`: OfficeCLI writes `display` for block equations.
pub(crate) static EQUATION_MODE: Tokens = Tokens::new("equation mode", &["display", "inline"], &[]);

// `ElementToNode` for `oMathPara` and `oMath`: the equation's mode, its
// LaTeX and its OMML. `latex` or `omml` seeds a new equation and replaces an
// existing one's content; `mode` chooses where a new one goes. An OLE
// equation object (`equation[N]` of a paragraph) reads `mtef` (its
// `Equation Native` stream, base64), `progId` and `error` (why its
// embedding cannot be read) instead of `omml`; `mtef` or `progId` on `add`
// makes a new MathType object, and `set` of `latex`, `omml` or `mtef`
// replaces an object's equation in its own kind.
crate::registry::registry! {
    pub(crate) EQUATION_PROPS, EQUATION_REGISTRY: Setter {
    writable(
        "mode",
        ValueType::Token(&EQUATION_MODE),
        Setter::EquationMode,
        Constraint::None,
        false,
    ),
    writable(
        "latex",
        ValueType::Text,
        Setter::EquationLatex,
        Constraint::NotEmpty,
        false,
    ),
    writable(
        "omml",
        ValueType::Text,
        Setter::EquationOmml,
        Constraint::NotEmpty,
        false,
    ),
    writable(
        "mtef",
        ValueType::Text,
        Setter::EquationMtef,
        Constraint::NotEmpty,
        false,
    ),
    read_add(
        "progId",
        ValueType::Text,
        Setter::EquationProgId,
        Constraint::NotEmpty,
    ),
    crate::registry::Entry::read(PropSpec::new("error", ValueType::Text)),
    // Another name for `latex`, which `get` reports.
    crate::registry::Entry {
        clear: false,
        ..write_set_add("formula", ValueType::Text, Setter::EquationLatex, Constraint::NotEmpty)
    },
    }
}

/// The index of `key` in `props`, checked at compile time.
pub(crate) const fn index_of(props: &[PropSpec], key: &str) -> usize {
    let wanted = key.as_bytes();
    let mut index = 0;
    while index < props.len() {
        let name = props[index].name.as_bytes();
        if name.len() == wanted.len() {
            let mut byte = 0;
            while byte < name.len() && name[byte] == wanted[byte] {
                byte += 1;
            }
            if byte == name.len() {
                return index;
            }
        }
        index += 1;
    }
    panic!("the key is not in the property table");
}

// ---------------------------------------------------------------------------
// Gaps
// ---------------------------------------------------------------------------

/// Declares one element gap per listed kind.
macro_rules! gaps {
    ($($name:ident: $element:literal, $follow_up:literal, $reason:literal;)+) => {
        $(
            static $name: GapSpec = GapSpec {
                subject: Subject::ElementWire($element),
                code: Code::UnsupportedCapability,
                follow_up: $follow_up,
                reason: $reason,
            };
        )+
    };
}

gaps! {
    SETTINGS_GAP: "settings", "not supported yet", "the settings part has no node adapter yet";
    THEME_GAP: "theme", "not supported yet", "the theme part has no node adapter yet";
}

/// A gap for an OfficeCLI element the table has no kind for:
/// naming it is `unsupported_capability`.
const fn unlisted_gap(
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

/// An element spec with the fields most kinds share.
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

/// An element the leaf cannot answer yet.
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

const fn identities(
    mut spec: ElementSpec<Kind>,
    identities: &'static [&'static str],
) -> ElementSpec<Kind> {
    spec.identities = identities;
    spec
}

/// The containers whose direct block children are paragraphs, tables,
/// content controls and equations.
const CONTAINERS: &[Kind] = &[Kind::Body, Kind::Cell, Kind::Sdt];

/// The parents of an equation: a block container holds display math, a
/// paragraph inline math.
const EQUATION_PARENTS: &[Kind] = &[Kind::Body, Kind::Cell, Kind::Sdt, Kind::Paragraph];

/// The block children of a cell or content control (a section break occurs
/// only in the body).
const BLOCKS: &[Kind] = &[Kind::Paragraph, Kind::Table, Kind::Sdt, Kind::Equation];

/// The DOCX spec table.
pub(crate) static SPEC: FormatSpec<Kind> = {
    use Kind as K;
    FormatSpec {
        root: K::Document,
        elements: &[
            element(
                K::Document,
                "document",
                &["document"],
                &[],
                &[
                    K::Body,
                    K::Styles,
                    K::Header,
                    K::Footer,
                    K::Numbering,
                    K::Footnotes,
                    K::Endnotes,
                    K::Comments,
                    K::SmartArt,
                    K::Bookmark,
                    K::Field,
                    K::FormField,
                    K::Toc,
                    K::Watermark,
                    K::Revision,
                    K::Section,
                ],
                &["/"],
                DOCUMENT_ROOT_PROPS,
            ),
            element(
                K::Body,
                "body",
                &["body"],
                &[K::Document],
                &[
                    K::Paragraph,
                    K::Table,
                    K::Sdt,
                    K::Equation,
                    K::Section,
                    K::TextBox,
                ],
                &["/body"],
                &[],
            ),
            identities(
                element(
                    K::Paragraph,
                    "paragraph",
                    &["p", "paragraph"],
                    &[K::Body, K::Cell, K::Sdt, K::TextBox],
                    &[
                        K::Run,
                        K::Hyperlink,
                        K::Picture,
                        K::Chart,
                        K::Shape,
                        K::Ole,
                        K::Equation,
                        K::Tab,
                        K::Break,
                        K::BookmarkEnd,
                        K::PermStart,
                        K::PermEnd,
                        K::Ptab,
                        K::Sdt,
                    ],
                    &[
                        "/body/p[N]",
                        "/body/p[@paraId=X]",
                        "/body/tbl[N]/tr[M]/tc[K]/p[J]",
                        "/body/sdt[N]/p[M]",
                        "/body/textbox[N]/p[M]",
                        "/header[N]/p[M]",
                        "/footnote[N]/p[M]",
                    ],
                    super::effective::keys::PARAGRAPH,
                ),
                &["paraId", "textId"],
            ),
            element(
                K::Run,
                "run",
                &["r", "run"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/r[M]"],
                super::effective::keys::RUN,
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
                K::Table,
                "table",
                &["table", "tbl"],
                CONTAINERS,
                &[K::Row],
                &["/body/tbl[N]", "/body/tbl[N]/tr[M]/tc[K]/tbl[J]"],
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
                BLOCKS,
                &["/body/tbl[N]/tr[M]/tc[K]"],
                CELL_PROPS,
            ),
            identities(
                element(
                    K::Sdt,
                    "sdt",
                    &["contentcontrol", "sdt"],
                    &[K::Body, K::Cell, K::Sdt, K::Paragraph],
                    BLOCKS,
                    &["/body/sdt[N]", "/body/sdt[@sdtId=X]", "/body/p[N]/sdt[M]"],
                    super::control::SDT_PROPS,
                ),
                &["sdtId"],
            ),
            element(
                K::Equation,
                "equation",
                &["equation", "math", "omath", "omathpara"],
                EQUATION_PARENTS,
                &[],
                &[
                    "/body/oMathPara[N]",
                    "/body/p[N]/oMath[M]",
                    "/body/p[N]/oMathPara[M]",
                    "/body/p[N]/equation[M]",
                ],
                &crate::format::equation::projection::<{ EQUATION_PROPS.len() }>(
                    litchi_core::FileFormat::Docx,
                    EQUATION_PROPS,
                ),
            ),
            element(
                K::Section,
                "section",
                &["section", "sectionbreak", "sectpr"],
                &[K::Body, K::Document],
                &[],
                &["/body/section[N]", "/section[N]"],
                super::section::SECTION_PROPS,
            ),
            // Story paragraphs are not listed children: unscoped `p`
            // queries stay in the main story.
            identities(
                element(
                    K::Header,
                    "header",
                    &["header"],
                    &[K::Document],
                    &[],
                    &["/header[N]", "/header[@type=T]"],
                    super::parts::STORY_PROPS,
                ),
                &["type"],
            ),
            identities(
                element(
                    K::Footer,
                    "footer",
                    &["footer"],
                    &[K::Document],
                    &[],
                    &["/footer[N]", "/footer[@type=T]"],
                    super::parts::STORY_PROPS,
                ),
                &["type"],
            ),
            element(
                K::Footnotes,
                "footnotes",
                &["footnotes"],
                &[K::Document],
                &[K::Footnote],
                &["/footnotes"],
                &[],
            ),
            identities(
                element(
                    K::Footnote,
                    "footnote",
                    &["footnote"],
                    &[K::Document, K::Footnotes],
                    &[],
                    &[
                        "/footnotes/footnote[N]",
                        "/footnote[N]",
                        "/footnote[@footnoteId=N]",
                    ],
                    super::parts::NOTE_PROPS,
                ),
                &["footnoteId"],
            ),
            element(
                K::Endnotes,
                "endnotes",
                &["endnotes"],
                &[K::Document],
                &[K::Endnote],
                &["/endnotes"],
                &[],
            ),
            identities(
                element(
                    K::Endnote,
                    "endnote",
                    &["endnote"],
                    &[K::Document, K::Endnotes],
                    &[],
                    &[
                        "/endnotes/endnote[N]",
                        "/endnote[N]",
                        "/endnote[@endnoteId=N]",
                    ],
                    super::parts::NOTE_PROPS,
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
                    &["/comments/comment[N]", "/comments/comment[@commentId=X]"],
                    COMMENT_PROPS,
                ),
                &["commentId"],
            ),
            element(
                K::Styles,
                "styles",
                &["styles"],
                &[K::Document],
                &[K::Style],
                &["/styles"],
                super::parts::STYLES_PROPS,
            ),
            element(
                K::Style,
                "style",
                &["style"],
                &[K::Styles],
                &[],
                &["/styles/<id or name>"],
                super::effective::keys::STYLES,
            ),
            element(
                K::Numbering,
                "numbering",
                &["numbering"],
                &[K::Document],
                &[K::AbstractNum, K::Num],
                &["/numbering"],
                super::parts::NUMBERING_PROPS,
            ),
            identities(
                element(
                    K::AbstractNum,
                    "abstractNum",
                    &["abstractnum"],
                    &[K::Numbering],
                    &[K::Level],
                    &["/numbering/abstractNum[N]", "/numbering/abstractNum[@id=N]"],
                    super::parts::ABSTRACT_NUM_PROPS,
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
                    &["/numbering/num[N]", "/numbering/num[@id=N]"],
                    super::parts::NUM_PROPS,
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
                    super::parts::LEVEL_PROPS,
                ),
                &["ilvl"],
            ),
            gap(
                K::Settings,
                "settings",
                &["settings"],
                &[K::Document],
                &["/settings"],
                &SETTINGS_GAP,
            ),
            gap(
                K::Theme,
                "theme",
                &["theme"],
                &[K::Document],
                &["/theme"],
                &THEME_GAP,
            ),
            identities(
                element(
                    K::Bookmark,
                    "bookmark",
                    &["bookmark"],
                    &[K::Document],
                    &[],
                    &["/bookmark[N]", "/bookmark[@name=X]"],
                    super::marks::BOOKMARK_PROPS,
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
                super::marks::FIELD_PROPS,
            ),
            identities(
                element(
                    K::FormField,
                    "formfield",
                    &["formfield"],
                    &[K::Document],
                    &[],
                    &["/formfield[N]", "/formfield[@name=X]"],
                    super::marks::write::forms::PROPS,
                ),
                &["name"],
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
                K::Chart,
                "chart",
                &["chart"],
                &[K::Paragraph, K::Document],
                &[K::Series, K::Axis],
                &["/body/p[N]/chart[M]", "/chart[N]", "/body/chart[N]"],
                super::chart::CHART_PROPS,
            ),
            element(
                K::Ole,
                "ole",
                &["embed", "object", "ole", "oleobject"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/ole[M]"],
                super::ole::PROPS,
            ),
            element(
                K::Toc,
                "toc",
                &["tableofcontents", "toc"],
                &[K::Document],
                &[],
                &["/toc[N]"],
                super::marks::TOC_PROPS,
            ),
            identities(
                element(
                    K::Revision,
                    "revision",
                    &["revision"],
                    &[K::Document],
                    &[],
                    &["/revision[N]"],
                    super::objects::REVISION_PROPS,
                ),
                &["id", "type"],
            ),
            element(
                K::Watermark,
                "watermark",
                &["watermark"],
                &[K::Document],
                &[],
                &["/watermark"],
                super::marks::WATERMARK_PROPS,
            ),
            element(
                K::TextBox,
                "textbox",
                &["textbox"],
                &[K::Body],
                // As for headers, enter this story only through its explicit scope.
                &[],
                &["/body/textbox[N]"],
                super::marks::TEXT_BOX_PROPS,
            ),
            element(
                K::Shape,
                "shape",
                &["shape"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/shape[M]"],
                super::objects::SHAPE_PROPS,
            ),
            element(
                K::Break,
                "break",
                &["br", "break", "pagebreak"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/break[M]"],
                super::marks::BREAK_PROPS,
            ),
            element(
                K::Tab,
                "tab",
                &["tab"],
                &[K::Paragraph],
                &[],
                &["/body/p[N]/tab[M]"],
                super::marks::TAB_PROPS,
            ),
            element(
                K::SmartArt,
                "smartart",
                &["smartart"],
                &[K::Document],
                &[K::Node],
                &["/smartart[N]", "/body/smartart[N]"],
                super::smartart::SMARTART_PROPS,
            ),
            element(
                K::Series,
                "series",
                &["series"],
                &[K::Chart],
                &[],
                &["/body/p[N]/chart[M]/series[K]", "/chart[N]/series[K]"],
                super::chart::SERIES_PROPS,
            ),
            // `role` selects an axis (`axis[@role=value]`) and is also an
            // ordinary property, as on PPTX.
            identities(
                element(
                    K::Axis,
                    "axis",
                    &["axis"],
                    &[K::Chart],
                    &[],
                    &[
                        "/body/p[N]/chart[M]/axis[@role=ROLE]",
                        "/body/p[N]/chart[M]/axis[N]",
                        "/chart[N]/axis[@role=ROLE]",
                    ],
                    super::chart::AXIS_PROPS,
                ),
                &["role"],
            ),
            element(
                K::Node,
                "node",
                &["node"],
                &[K::SmartArt, K::Node],
                &[K::Node],
                &["/smartart[N]/node[K]", "/smartart[N]/node[K]/node[J]"],
                super::smartart::NODE_PROPS,
            ),
            // Not a listed table child: table views and child counts stay
            // the rows.
            element(
                K::Column,
                "column",
                &["col", "column"],
                &[K::Table],
                &[],
                &["/body/tbl[N]/col[M]"],
                COLUMN_PROPS,
            ),
            identities(
                element(
                    K::BookmarkEnd,
                    "bookmarkEnd",
                    &["bookmarkend"],
                    &[K::Paragraph, K::Document],
                    &[],
                    &[
                        "/bookmarkEnd[N]",
                        "/bookmarkEnd[@id=X]",
                        "/body/p[N]/bookmarkEnd[M]",
                    ],
                    super::marks::inline::BOOKMARK_END_PROPS,
                ),
                &["id"],
            ),
            identities(
                element(
                    K::PermStart,
                    "permStart",
                    &["permstart"],
                    &[K::Paragraph],
                    &[],
                    &["/body/p[N]/permStart[M]", "/body/p[N]/permStart[@id=X]"],
                    super::marks::inline::PERM_START_PROPS,
                ),
                &["id"],
            ),
            identities(
                element(
                    K::PermEnd,
                    "permEnd",
                    &["permend"],
                    &[K::Paragraph],
                    &[],
                    &["/body/p[N]/permEnd[M]", "/body/p[N]/permEnd[@id=X]"],
                    super::marks::inline::PERM_END_PROPS,
                ),
                &["id"],
            ),
            element(
                K::Ptab,
                "ptab",
                &["positionaltab", "ptab"],
                &[K::Paragraph],
                &[],
                &[
                    "/body/p[N]/ptab[M]",
                    "/header[N]/p[M]/ptab[K]",
                    "/footer[N]/p[M]/ptab[K]",
                ],
                super::marks::inline::PTAB_PROPS,
            ),
        ],
        gaps: &[
            unlisted_gap(
                "fieldChar",
                "none: out of scope",
                "a complex field is one field node (begin, instruction, result and end); its field-character and instruction runs are not separate elements",
            ),
            unlisted_gap(
                "instrText",
                "none: out of scope",
                "a complex field is one field node (begin, instruction, result and end); its field-character and instruction runs are not separate elements",
            ),
            GapSpec {
                subject: Subject::ElementWire("diagram"),
                code: Code::UnsupportedPath,
                follow_up: "none: out of scope",
                reason: "OfficeCLI's diagram renders Mermaid text into shapes or a picture; rendering is outside the unified API, and SmartArt is the smartart element",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "set",
                    element: "paragraph",
                    context: "wrapped-or-unproven-selection",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraphs in cells and content controls are edited through proven element paths; paragraphs in w:customXml wrappers, wrapped rows or cells, or markup-compatibility content selected outside runs have no proven raw position; alternate content inside runs keeps every position",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "set",
                    element: "run",
                    context: "wrapped-or-unproven-selection",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "direct and hyperlink runs have physical ordinals; text runs in smart tags, tracked insertions and custom XML have proven source ranges; field interiors, deleted runs and other ambiguous wrappers cannot be edited by paragraph run ordinal",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "set",
                    element: "paragraph/run",
                    context: "mixed-paragraph-run-fanout",
                },
                code: Code::UnsupportedCapability,
                follow_up: "homogeneous mutation fanout",
                reason: "one DOCX mutation admits one target kind, so a paragraph/run union is refused before staging rather than applying a descendant ordinal to the wrong leaf",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "set",
                    element: "paragraph/run",
                    context: "managed-transaction",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "the formatting transaction has not proven edit admission and publication for execution-context-managed DOCX owners; the read projection remains available",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "set",
                    element: "paragraph/run",
                    context: "complex-leaf-content",
                },
                code: Code::UnsupportedCapability,
                follow_up: "text-box stories",
                reason: "fields and other nested or unmodeled run content lack a proven raw ownership and address mapping for leaf edits; markup-compatibility alternate content in a run is one opaque object, so a text set over one whose branches hold text (a text box) is refused",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "add",
                    element: "paragraph/run",
                    context: "managed-transaction",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "structural insertion uses the unmanaged DOCX transaction path; execution-context-managed owners refuse the leaf splice until managed admission is proven",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "add",
                    element: "paragraph",
                    context: "wrapped-or-unproven-parent",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraphs are added under the body, cells and block content controls; parents whose raw position is not proven are refused",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "add",
                    element: "run",
                    context: "wrapped-or-unproven-parent",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "runs are added beside the direct runs of any proven paragraph; insertion inside a hyperlink and under wrapped paragraphs is refused",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "remove",
                    element: "paragraph/run",
                    context: "managed-transaction",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "structural removal uses the unmanaged DOCX transaction path; execution-context-managed owners refuse the leaf splice until managed admission is proven",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "remove",
                    element: "paragraph/run",
                    context: "wrapped-or-unproven-selection",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraphs, runs, hyperlinks, tables, rows, cells and content controls are removed through proven element paths; wrapped selections, the last paragraph of a cell, the last cell of a row and the last row of a table are refused",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "remove",
                    element: "paragraph/run",
                    context: "complex-leaf-content",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraph and run dependency scans refuse open ranges, field interiors, tracked changes and story references rather than dropping their relationships",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "move",
                    element: "paragraph/run",
                    context: "managed-transaction",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraph and direct-run movement use the unmanaged DOCX transaction path; execution-context-managed owners refuse the leaf splice until managed admission is proven",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "move",
                    element: "paragraph/run",
                    context: "wrapped-or-unproven-selection",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "body paragraphs, direct runs, tables, rows and nested paragraphs move through proven anchors; nested runs and wrapped selections have no proven anchor",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "move",
                    element: "paragraph/run",
                    context: "complex-leaf-content",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraph and direct-run movement preserves exact source fragments but refuses open ranges, field interiors, namespace changes, tracked changes and unmodeled dependencies",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "swap",
                    element: "paragraph/run",
                    context: "managed-transaction",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraph and direct-run swapping compose unmanaged fragment moves; execution-context-managed owners refuse the leaf splice until managed admission is proven",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "swap",
                    element: "paragraph/run",
                    context: "nested-or-unproven-selection",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "only direct main-body paragraphs or direct runs can be swapped; nested and wrapped selections have no proven anchors",
            },
            GapSpec {
                subject: Subject::OperationWire {
                    verb: "swap",
                    element: "paragraph/run",
                    context: "complex-leaf-content",
                },
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "paragraph and direct-run swapping preserves exact source fragments but refuses field interiors, namespace changes, tracked changes and unmodeled dependencies",
            },
            GapSpec {
                subject: Subject::ViewWire("html"),
                code: Code::UnsupportedCapability,
                follow_up: "not supported yet",
                reason: "rendering is outside the unified layer",
            },
        ],
    }
};

check_format_spec!(SPEC);

const _: () = assert!(
    SPEC.elements.len() <= 128,
    "a query kind set holds 128 kinds"
);
