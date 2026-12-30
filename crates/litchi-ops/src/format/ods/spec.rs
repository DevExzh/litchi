//! ODS workbook vocabulary, property tables and capability gaps.
//!
//! The adapter shares the workbook family's element kinds and path tree
//! (`format::workbook::spec`). The leaf owns typed worksheets, named
//! ranges and expressions, cell annotations and merge spans, which this
//! table projects; the rest of the vocabulary is listed as explicit gaps
//! with their follow-ups, so a query never manufactures a node the leaf
//! does not model.

use crate::error::Code;
use crate::format::workbook::spec as workbook;
use crate::node::spec::{
    Access as ReadAccess, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{ColorContext, LengthSpec, Tokens, ValueType};
pub(crate) use workbook::{Kind, WorkbookKey};

/// The ODF value types of a cell, as the `type` key reports them.
pub(crate) static CELL_TYPE: Tokens = Tokens::new(
    "ODS cell type",
    &[
        "Number",
        "String",
        "Boolean",
        "Date",
        "Time",
        "Currency",
        "Percentage",
        "Unknown",
    ],
    &[],
);

const fn metadata(mut prop: PropSpec) -> PropSpec {
    prop.access.set = true;
    prop.admission.clear = true;
    prop
}

/// The shared metadata projection followed by ODS calculation settings.
pub(crate) static WORKBOOK_PROPS: &[PropSpec] = &[
    metadata(workbook::WORKBOOK_PROPS[0]),
    metadata(workbook::WORKBOOK_PROPS[1]),
    metadata(workbook::WORKBOOK_PROPS[2]),
    metadata(workbook::WORKBOOK_PROPS[3]),
    metadata(workbook::WORKBOOK_PROPS[4]),
    workbook::WORKBOOK_PROPS[5],
    metadata(workbook::WORKBOOK_PROPS[6]),
    workbook::WORKBOOK_PROPS[7],
    workbook::WORKBOOK_PROPS[8],
    workbook::WORKBOOK_PROPS[9],
    super::settings::PROPS[0],
    super::settings::PROPS[1],
    super::settings::PROPS[2],
    super::settings::PROPS[3],
    super::settings::PROPS[4],
    super::settings::PROPS[5],
    super::settings::PROPS[6],
    workbook::WORKBOOK_PROPS[11],
];

pub(super) use super::layout::{COLUMN_PROPS, ROW_PROPS, SHEET_PROPS};

/// The cell keys, in [`CELL_PROPS`] order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellKey {
    Type,
    Formula,
    CachedValue,
    Empty,
    Merge,
    MergeAnchor,
    Link,
    Tooltip,
    Display,
    Value,
}

impl CellKey {
    const ALL: [Self; 9] = [
        Self::Type,
        Self::Formula,
        Self::CachedValue,
        Self::Empty,
        Self::Merge,
        Self::MergeAnchor,
        Self::Link,
        Self::Display,
        Self::Value,
    ];

    pub(crate) fn at(index: usize) -> Option<Self> {
        if index == CELL_PROPS.len() - 1 {
            return Some(Self::Tooltip);
        }
        Self::ALL.get(index).copied()
    }
}

/// A cell: its ODF value type, its inert OpenFormula token (stored
/// verbatim, `of:=SUM([.A1:.A3])`), the formula's cached display, the blank
/// fact, its merge span and its first hyperlink. The direct cell style name
/// is the node view's `style` member.
pub(crate) static CELL_PROPS: &[PropSpec] = CELL_CAPABILITY_PROPS
    .split_at(CELL_CAPABILITY_PROPS.len() - 5)
    .0;

// Keep the readable prefix and the write-only keys in one allocation.
static CELL_CAPABILITY_PROPS: &[PropSpec] = &[
    PropSpec {
        ty: ValueType::Token(&CELL_TYPE),
        ..CELL_WRITE_PROPS[33]
    },
    CELL_WRITE_PROPS[2],
    PropSpec::new("cachedValue", ValueType::Text),
    PropSpec::new("empty", ValueType::Bool),
    CELL_ONLY[3],
    PropSpec::new("mergeAnchor", ValueType::Bool),
    CELL_ONLY[0],
    CELL_ONLY[2],
    CELL_WRITE_PROPS[0],
    CELL_WRITE_PROPS[4],
    CELL_WRITE_PROPS[5],
    CELL_WRITE_PROPS[6],
    CELL_WRITE_PROPS[7],
    CELL_WRITE_PROPS[8],
    CELL_WRITE_PROPS[9],
    CELL_WRITE_PROPS[10],
    CELL_WRITE_PROPS[11],
    CELL_WRITE_PROPS[12],
    CELL_WRITE_PROPS[13],
    CELL_WRITE_PROPS[14],
    CELL_WRITE_PROPS[15],
    CELL_WRITE_PROPS[16],
    CELL_WRITE_PROPS[17],
    CELL_WRITE_PROPS[18],
    CELL_WRITE_PROPS[19],
    CELL_WRITE_PROPS[20],
    CELL_WRITE_PROPS[21],
    CELL_WRITE_PROPS[22],
    CELL_WRITE_PROPS[23],
    CELL_WRITE_PROPS[24],
    CELL_WRITE_PROPS[25],
    CELL_WRITE_PROPS[26],
    CELL_WRITE_PROPS[27],
    CELL_WRITE_PROPS[28],
    CELL_WRITE_PROPS[29],
    CELL_WRITE_PROPS[30],
    CELL_ONLY[1],
    CELL_WRITE_PROPS[31],
    CELL_WRITE_PROPS[32],
    Entry {
        spec: write_only("ref", ValueType::Text),
        access: Access::Add(()),
        constraint: Constraint::NotEmpty,
        clear: false,
    }
    .readable(),
    CELL_WRITE_PROPS[1],
    CELL_WRITE_PROPS[3],
];

/// A range: whether it is exactly one merged span.
pub(crate) static RANGE_PROPS: &[PropSpec] = &[PropSpec::new("merge", ValueType::Bool)];

/// A named range or named expression, in [`NAMED_RANGE_PROPS`] order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NamedRangeKey {
    Name,
    Ref,
    Scope,
}

impl NamedRangeKey {
    const ALL: [Self; 3] = [Self::Name, Self::Ref, Self::Scope];

    pub(crate) fn at(index: usize) -> Option<Self> {
        Self::ALL.get(index).copied()
    }
}

/// A named range (`table:named-range`) or expression
/// (`table:named-expression`): its name, ODF reference or expression, and
/// scope (`workbook` or the owning sheet's name).
pub(crate) static NAMED_RANGE_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("ref", ValueType::Text),
    PropSpec::new("scope", ValueType::Text),
];

/// A cell annotation, in [`COMMENT_PROPS`] order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CommentKey {
    Ref,
    Author,
    Text,
    Date,
    AnchoredTo,
}

impl CommentKey {
    const ALL: [Self; 5] = [
        Self::Ref,
        Self::Author,
        Self::Text,
        Self::Date,
        Self::AnchoredTo,
    ];

    pub(crate) fn at(index: usize) -> Option<Self> {
        Self::ALL.get(index).copied()
    }
}

/// A cell annotation (`office:annotation`): its anchor cell, `dc:creator`,
/// plain text, `dc:date` and the path of its cell (OfficeCLI's comment keys
/// plus the date).
pub(crate) static COMMENT_PROPS: &[PropSpec] = &[
    PropSpec::new("ref", ValueType::Text),
    PropSpec::new("author", ValueType::Text),
    PropSpec::new("text", ValueType::Text),
    PropSpec::new("date", ValueType::Text),
    PropSpec::new("anchoredTo", ValueType::Text),
];

/// A merged span: its A1 range.
pub(crate) static MERGE_PROPS: &[PropSpec] = &[PropSpec::new("ref", ValueType::Text)];

/// A write-only key: admitted by `set`, never read or queried.
const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access = ReadAccess {
        get: false,
        set: false,
        add: false,
    };
    spec
}

/// The cell assignments the unified ODS writer stages.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellSetter {
    /// A scalar value; `null` clears the value and keeps the direct style.
    Value,
    Type,
    /// `clear=true`: the value, formula and links go; the direct style stays.
    Clear,
    /// An inert OpenFormula token; `null` removes the formula and keeps the
    /// cached value.
    Formula,
    /// A direct cell style reference by name; `null` removes it.
    Style,
    Format(FormatKey),
    Link,
    Tooltip,
    Display,
    Merge,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum FormatKey {
    Bold,
    Italic,
    Name,
    Size,
    Color,
    Fill,
    Wrap,
    Border(usize),
    BorderColor,
    DiagonalColor,
    Direction(usize),
    Horizontal,
    Vertical,
    Indent,
    Shrink,
    Rotation,
    ReadingOrder,
    Underline,
    Strike,
    Sub,
    Super,
    Locked,
    NumberFormat,
}

pub(super) static LINE: Tokens = Tokens::new(
    "border style",
    &[
        "none",
        "thin",
        "medium",
        "thick",
        "hair",
        "dashed",
        "mediumDashed",
        "dotted",
        "double",
        "dashDot",
        "mediumDashDot",
        "dashDotDot",
        "mediumDashDotDot",
    ],
    &[],
);
static HORIZONTAL: Tokens = Tokens::new(
    "horizontal alignment",
    &["general", "left", "center", "right", "justify"],
    &[],
);
static VERTICAL: Tokens = Tokens::new("vertical alignment", &["top", "center", "bottom"], &[]);
static UNDERLINE: Tokens = Tokens::new("underline", &["none", "single", "double"], &[]);

/// Cell assignments. `text` names `value`, as in the other workbook
/// registries.
static CELL_ENTRIES: [Entry<CellSetter>; 38] = {
    use FormatKey::*;
    use ValueType::{Bool, Int, Token};
    let line = Token(&LINE);
    let color = ValueType::Color(ColorContext::Spreadsheet);
    [
        Entry {
            spec: PropSpec::new("value", ValueType::Scalar),
            access: Access::SetAndAdd(CellSetter::Value),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: write_only("clear", Bool),
            access: Access::SetAndAdd(CellSetter::Clear),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("formula", ValueType::Text),
            access: Access::SetAndAdd(CellSetter::Formula),
            constraint: Constraint::NotEmpty,
            clear: true,
        },
        Entry {
            spec: write_only("style", ValueType::Text),
            access: Access::SetAndAdd(CellSetter::Style),
            constraint: Constraint::NotEmpty,
            clear: true,
        },
        format_entry("font.bold", Bool, Bold),
        format_entry("font.italic", Bool, Italic),
        format_entry("font.name", ValueType::Text, Name),
        format_entry("font.size", ValueType::Length(LengthSpec::FONT_SIZE), Size),
        format_entry(
            "font.color",
            ValueType::Color(ColorContext::Spreadsheet),
            Color,
        ),
        format_entry("fill", ValueType::Color(ColorContext::Spreadsheet), Fill),
        format_entry("alignment.wrapText", Bool, Wrap),
        format_entry("border.top", line, Border(0)),
        format_entry("border.bottom", line, Border(1)),
        format_entry("border.left", line, Border(2)),
        format_entry("border.right", line, Border(3)),
        format_entry("border.diagonal", line, Border(4)),
        format_entry("border.diagonal.color", color, DiagonalColor),
        format_entry("border.diagonalDown", Bool, Direction(0)),
        format_entry("border.diagonalUp", Bool, Direction(1)),
        format_entry("alignment.horizontal", Token(&HORIZONTAL), Horizontal),
        format_entry("alignment.vertical", Token(&VERTICAL), Vertical),
        format_entry("alignment.indent", Int, Indent),
        format_entry("alignment.shrinkToFit", Bool, Shrink),
        format_entry("alignment.textRotation", Int, Rotation),
        format_entry(
            "alignment.readingOrder",
            Token(&workbook::READING_ORDER),
            ReadingOrder,
        ),
        format_entry("underline", Token(&UNDERLINE), Underline),
        format_entry("strike", Bool, Strike),
        format_entry("subscript", Bool, Sub),
        format_entry("superscript", Bool, Super),
        format_entry("numberformat", ValueType::Text, NumberFormat),
        format_entry("protection.locked", Bool, Locked),
        format_entry("border.all", line, Border(5)),
        format_entry("border.color", color, BorderColor),
        crate::format::workbook::cell_type::assignment(CellSetter::Type),
        cell_only("link", CellSetter::Link),
        cell_only("tooltip", CellSetter::Tooltip),
        cell_only("display", CellSetter::Display),
        cell_only("merge", CellSetter::Merge),
    ]
};

// Project just the setter keys for indexed reads, so no second entry table is needed.
pub(super) static FORMAT_KEYS: [FormatKey; CELL_WRITE_PROPS.len() - 5] = {
    let mut keys = [FormatKey::Bold; CELL_WRITE_PROPS.len() - 5];
    let mut i = 0;
    while i < keys.len() {
        if let Access::SetAndAdd(CellSetter::Format(key)) = CELL_ENTRIES[i + 4].access {
            keys[i] = key;
        }
        i += 1;
    }
    keys
};

pub(crate) static CELL_WRITE_TABLE: Table<CellSetter, 38, 5> = Table::new(
    CELL_ENTRIES,
    [
        Alias {
            name: "text",
            entry: 0,
        },
        Alias {
            name: "locked",
            entry: 30,
        },
        Alias {
            name: "border",
            entry: 31,
        },
        Alias {
            name: "url",
            entry: 34,
        },
        Alias {
            name: "screentip",
            entry: 35,
        },
    ],
);

const fn cell_only(name: &'static str, setter: CellSetter) -> Entry<CellSetter> {
    Entry {
        spec: PropSpec::new(name, ValueType::Text),
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear: true,
    }
}

// Only the prefix broadcasts to ranges. Range merges have their own boolean setter.
static WRITES: &[PropSpec] = &CELL_WRITE_TABLE.readable();
pub(super) static CELL_WRITE_PROPS: &[PropSpec] = WRITES.split_at(34).0;
static CELL_ONLY: &[PropSpec] = WRITES.split_at(34).1;

const fn format_entry(name: &'static str, ty: ValueType, key: FormatKey) -> Entry<CellSetter> {
    Entry {
        spec: match key {
            FormatKey::Border(5) | FormatKey::BorderColor => write_only(name, ty),
            _ => PropSpec::new(name, ty),
        },
        access: Access::SetAndAdd(CellSetter::Format(key)),
        constraint: match key {
            FormatKey::Indent => Constraint::Int { min: 0, max: 255 },
            FormatKey::Rotation => Constraint::Int { min: 0, max: 180 },
            _ => Constraint::None,
        },
        clear: false,
    }
}

/// The range merge assignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum MergeSetter {
    Merge,
}

/// `merge=true` spans the range from its first cell; `merge=false` (or
/// `null`) removes a span anchored there.
pub(crate) const MERGE_WRITE_TABLE: Table<MergeSetter, 1, 0> = Table::new(
    [Entry {
        spec: PropSpec::new("merge", ValueType::Bool),
        access: Access::Set(MergeSetter::Merge),
        constraint: Constraint::None,
        clear: true,
    }],
    [],
);

pub(crate) const MERGE_WRITE_PROPS: &[PropSpec] = &MERGE_WRITE_TABLE.readable();

/// Named-range assignments; `add` takes `name` and `ref` (required) and an
/// optional sheet `scope`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NameSetter {
    Name,
    Ref,
    Scope,
}

pub(crate) const NAME_WRITE_TABLE: Table<NameSetter, 3, 0> = Table::new(
    [
        Entry {
            spec: PropSpec::new("name", ValueType::Text),
            access: Access::SetAndAdd(NameSetter::Name),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("ref", ValueType::Text),
            access: Access::SetAndAdd(NameSetter::Ref),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("scope", ValueType::Text),
            access: Access::Add(NameSetter::Scope),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
    ],
    [],
);

pub(crate) const NAME_WRITE_PROPS: &[PropSpec] = &NAME_WRITE_TABLE.readable();

/// Annotation assignments; `add` under a cell or a sheet (with `ref`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CommentSetter {
    Ref,
    Author,
    Text,
    Date,
}

pub(crate) const COMMENT_WRITE_TABLE: Table<CommentSetter, 4, 0> = Table::new(
    [
        Entry {
            spec: PropSpec::new("ref", ValueType::Text),
            access: Access::Add(CommentSetter::Ref),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("author", ValueType::Text),
            access: Access::SetAndAdd(CommentSetter::Author),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: PropSpec::new("text", ValueType::Text),
            access: Access::SetAndAdd(CommentSetter::Text),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("date", ValueType::Text),
            access: Access::SetAndAdd(CommentSetter::Date),
            constraint: Constraint::NotEmpty,
            clear: true,
        },
    ],
    [],
);

pub(crate) const COMMENT_WRITE_PROPS: &[PropSpec] = &COMMENT_WRITE_TABLE.readable();

const fn same_name(left: &str, right: &str) -> bool {
    let left = left.as_bytes();
    let right = right.as_bytes();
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

/// A read table with the set and add flags of a write table merged in.
const fn merged<const N: usize>(read: &[PropSpec], write: &[PropSpec]) -> [PropSpec; N] {
    let mut props = [PropSpec::new("", ValueType::Text); N];
    let mut index = 0;
    while index < N {
        let mut prop = read[index];
        let mut write_index = 0;
        while write_index < write.len() {
            if same_name(prop.name, write[write_index].name) {
                prop.access.set = write[write_index].access.set;
                prop.access.add = write[write_index].access.add;
                prop.admission = write[write_index].admission;
            }
            write_index += 1;
        }
        props[index] = prop;
        index += 1;
    }
    props
}

/// The range capability projection: `merge`, then the cell setters a range
/// broadcasts.
const fn range_capability_array() -> [PropSpec; RANGE_PROPS.len() + CELL_WRITE_PROPS.len()] {
    let mut props =
        [PropSpec::new("", ValueType::Text); RANGE_PROPS.len() + CELL_WRITE_PROPS.len()];
    let read: [PropSpec; RANGE_PROPS.len()] = merged(RANGE_PROPS, MERGE_WRITE_PROPS);
    props[0] = read[0];
    let mut index = 0;
    while index < CELL_WRITE_PROPS.len() {
        let mut prop = CELL_WRITE_PROPS[index];
        prop.access.get = false;
        prop.access.add = false;
        props[RANGE_PROPS.len() + index] = prop;
        index += 1;
    }
    props[34].ty = ValueType::Token(&crate::format::workbook::cell_type::ODS_TYPES);
    props
}

static RANGE_CAPABILITY_PROPS: [PropSpec; RANGE_PROPS.len() + CELL_WRITE_PROPS.len()] =
    range_capability_array();
static NAME_CAPABILITY_PROPS: [PropSpec; 3] = merged(NAMED_RANGE_PROPS, NAME_WRITE_PROPS);
static COMMENT_CAPABILITY_PROPS: [PropSpec; 5] = merged(COMMENT_PROPS, COMMENT_WRITE_PROPS);

/// The capability projection of one element's properties, when it differs
/// from the read table.
pub(crate) fn capability_props(element: &str) -> Option<&'static [PropSpec]> {
    match element {
        "chart" => Some(&super::charts::create::PROPS),
        "cell" => Some(CELL_CAPABILITY_PROPS),
        "range" => Some(&RANGE_CAPABILITY_PROPS),
        "sheet" => Some(SHEET_PROPS),
        "namedrange" => Some(&NAME_CAPABILITY_PROPS),
        "comment" => Some(&COMMENT_CAPABILITY_PROPS),
        _ => None,
    }
}

const fn gap(element: &'static str, follow_up: &'static str, reason: &'static str) -> GapSpec {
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

const FOLLOW_UP: &str = "ODS adapter follow-up";

static TABLE_GAP: GapSpec = gap(
    "table",
    FOLLOW_UP,
    "ODS database ranges are read by the leaf but not projected into unified table nodes yet",
);
static SERIES_GAP: GapSpec = gap(
    "series",
    FOLLOW_UP,
    "ODS chart series are not projected into unified nodes yet",
);
static PIVOT_GAP: GapSpec = gap(
    "pivottable",
    FOLLOW_UP,
    "ODS data pilot tables are read by the leaf but not projected into unified nodes yet",
);
static SLICER_GAP: GapSpec = gap(
    "slicer",
    "none: OpenDocument has no slicer element",
    "OpenDocument spreadsheets have no slicer concept",
);
static SPARKLINE_GAP: GapSpec = gap(
    "sparkline",
    FOLLOW_UP,
    "ODS sparkline groups are read by the leaf but not projected into unified nodes yet",
);
static OLE_GAP: GapSpec = gap(
    "ole",
    FOLLOW_UP,
    "ODS embedded objects are read by the leaf but not projected into unified nodes yet",
);

const fn with_props(
    element: &'static ElementSpec<Kind>,
    props: &'static [PropSpec],
) -> ElementSpec<Kind> {
    ElementSpec {
        kind: element.kind,
        element: crate::vocab::kind_of(element.name()),
        aliases: element.aliases,
        parents: element.parents,
        children: element.children,
        identities: element.identities,
        paths: element.paths,
        props,
        gap: None,
    }
}

const fn with_gap(element: &'static ElementSpec<Kind>, gap: &'static GapSpec) -> ElementSpec<Kind> {
    ElementSpec {
        kind: element.kind,
        element: crate::vocab::kind_of(element.name()),
        aliases: element.aliases,
        parents: element.parents,
        children: element.children,
        identities: element.identities,
        paths: element.paths,
        props: &[],
        gap: Some(gap),
    }
}

static ELEMENTS: [ElementSpec<Kind>; 28] = [
    with_props(&workbook::SPEC.elements[0], WORKBOOK_PROPS),
    with_props(&workbook::SPEC.elements[1], SHEET_PROPS),
    with_props(&workbook::SPEC.elements[2], CELL_PROPS),
    with_props(&workbook::SPEC.elements[3], RANGE_PROPS),
    with_props(&workbook::SPEC.elements[4], ROW_PROPS),
    with_props(&workbook::SPEC.elements[5], COLUMN_PROPS),
    with_gap(&workbook::SPEC.elements[6], &TABLE_GAP),
    with_props(&workbook::SPEC.elements[7], NAMED_RANGE_PROPS),
    with_props(&workbook::SPEC.elements[8], COMMENT_PROPS),
    with_props(&workbook::SPEC.elements[9], crate::format::odf_chart::CHART),
    with_gap(&workbook::SPEC.elements[10], &SERIES_GAP),
    ElementSpec {
        identities: &["role"],
        paths: &[
            "/<sheet>/chart[N]/axis[@role=<role>]",
            "/<sheet>/chart[N]/axis[N]",
        ],
        ..with_props(&workbook::SPEC.elements[11], crate::format::odf_chart::AXIS)
    },
    with_gap(&workbook::SPEC.elements[12], &PIVOT_GAP),
    with_gap(&workbook::SPEC.elements[13], &SLICER_GAP),
    with_gap(&workbook::SPEC.elements[14], &SPARKLINE_GAP),
    with_props(
        &workbook::SPEC.elements[15],
        super::features::VALIDATION_PROPS,
    ),
    with_props(&workbook::SPEC.elements[16], super::features::CF_PROPS),
    with_props(
        &workbook::SPEC.elements[17],
        super::features::AUTOFILTER_PROPS,
    ),
    with_props(
        &workbook::SPEC.elements[18],
        super::features::HYPERLINK_PROPS,
    ),
    with_props(&workbook::SPEC.elements[19], MERGE_PROPS),
    with_props(&workbook::SPEC.elements[20], super::features::PICTURE_PROPS),
    with_props(&workbook::SPEC.elements[21], super::features::SHAPE_PROPS),
    with_gap(&workbook::SPEC.elements[22], &OLE_GAP),
    with_props(
        &workbook::SPEC.elements[23],
        super::features::ROW_BREAK_PROPS,
    ),
    with_props(
        &workbook::SPEC.elements[24],
        super::features::COL_BREAK_PROPS,
    ),
    with_props(&workbook::SPEC.elements[25], super::runs::RUN_PROPS),
    ElementSpec {
        ..workbook::SPEC.elements[26]
    },
    with_gap(
        &workbook::SPEC.elements[27],
        &gap(
            "detectedtable",
            "header-row table detection in queries",
            "ODS needs a detector over repeated rows and columns",
        ),
    ),
];

pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: workbook::SPEC.root,
    elements: &ELEMENTS,
    gaps: &[
        GapSpec {
            subject: Subject::OperationWire {
                verb: "query",
                element: "row",
                context: "header-column-predicates",
            },
            code: Code::UnsupportedCapability,
            follow_up: FOLLOW_UP,
            reason: "ODS does not yet bind row predicate names to header columns",
        },
        GapSpec {
            subject: Subject::OperationWire {
                verb: "query",
                element: "cell",
                context: "styled-blank-cells",
            },
            code: Code::UnsupportedCapability,
            follow_up: FOLLOW_UP,
            reason: "queries enumerate content cells (a value, text, formula, link or merge span); styled blank padding runs are addressable by coordinate only",
        },
        property_gap(
            "cell",
            "computedValue",
            FOLLOW_UP,
            "ODS formulas use OpenFormula syntax; `File::evaluate` covers the Excel-syntax workbook formats only",
        ),
    ],
};

check_format_spec!(SPEC);

/// Elements whose properties the unified ODS writer sets (the worksheet
/// features included).
pub(crate) const SETTABLE: &[&str] = &[
    "workbook",
    "run",
    "chart",
    "axis",
    "cell",
    "range",
    "row",
    "col",
    "sheet",
    "namedrange",
    "comment",
    "hyperlink",
    "picture",
    "shape",
    "cf",
    "dataValidation",
    "autofilter",
    "rowbreak",
    "colbreak",
];
/// Elements the unified ODS writer adds.
pub(crate) const ADDABLE: &[&str] = &[
    "chart",
    "run",
    "cell",
    "sheet",
    "row",
    "col",
    "namedrange",
    "comment",
    "hyperlink",
    "picture",
    "shape",
    "cf",
    "dataValidation",
    "autofilter",
    "rowbreak",
    "colbreak",
];
/// Elements the unified ODS writer removes.
pub(crate) const REMOVABLE: &[&str] = &[
    "chart",
    "cell",
    "range",
    "sheet",
    "row",
    "col",
    "namedrange",
    "comment",
    "mergeCell",
    "hyperlink",
    "picture",
    "shape",
    "cf",
    "dataValidation",
    "autofilter",
    "rowbreak",
    "colbreak",
];

const fn operation_gap(
    verb: &'static str,
    element: &'static str,
    context: &'static str,
    reason: &'static str,
) -> GapSpec {
    GapSpec {
        subject: Subject::OperationWire {
            verb,
            element,
            context,
        },
        code: Code::UnsupportedCapability,
        follow_up: FOLLOW_UP,
        reason,
    }
}

/// Write families that remain element- or property-level gaps. The
/// integrated verbs are listed by [`SETTABLE`], [`ADDABLE`] and
/// [`REMOVABLE`]; these rows keep the rest visible.
pub(crate) static WRITE_GAPS: [GapSpec; 12] = [
    operation_gap(
        "get",
        "metadata",
        "path-read",
        "`set(\"/metadata\", ..)` writes meta.xml; the path is set-only, and reads go through File::metadata() and the workbook root",
    ),
    operation_gap(
        "set",
        "metadata",
        "unowned-fields",
        "the ODF metadata family writes title, subject, description, author, lastModifiedBy, language and keywords; created, modified, revision, template, statistics and custom.<name> are refused",
    ),
    operation_gap(
        "set",
        "cell",
        "formatting-properties",
        "Formatting requires one reproducible base style. Number formats support fixed decimals, grouping, percentages, yyyy-mm-dd and hh:mm:ss. Only Litchi-generated number styles read back as format codes. Changing the number format leaves cached display text unchanged. Dumps retain font, fill and wrapping and omit other cell formatting.",
    ),
    operation_gap(
        "set",
        "cell",
        "formula-evaluation",
        "an authored OpenFormula is stored inert with the cell's cached value (or none); the unified layer does not evaluate ODS formulas",
    ),
    operation_gap(
        "set",
        "sheet",
        "producer-table-markup",
        "Sheet renames can update formulas, named ranges, validations, drawing anchors and packaged chart references. Unsupported references, forms, protection or other dependent content can prevent a rename.",
    ),
    operation_gap(
        "move",
        "sheet",
        "native-dependency-closure",
        "Sheet moves can preserve pictures, shapes and packaged charts. Scripts, tracked changes and unsupported settings, ranges or objects can prevent a move.",
    ),
    operation_gap(
        "add",
        "row",
        "logical-row-shift",
        "Row shifts update cell formulas, merges, drawing anchors and cell notes. Edits that split a merge or affect positioned notes, unsupported objects or ranges can be refused.",
    ),
    operation_gap(
        "add",
        "col",
        "logical-column-shift",
        "Column shifts update cell formulas, merges, drawing anchors and cell notes. Edits that split a merge or affect positioned notes, unsupported objects or ranges can be refused.",
    ),
    operation_gap(
        "set",
        "namedrange",
        "scope",
        "a named range's scope is fixed once added; named expressions are retargeted through `ref` and are not added",
    ),
    operation_gap(
        "set",
        "sheet",
        "flat-view",
        "freeze, zoom and gridlines require a packaged ODS settings.xml part. Flat spreadsheets retain their original view",
    ),
    operation_gap(
        "set",
        "workbook",
        "flat-odf",
        "flat spreadsheets (.fods) use a packaged projection. Changes that add package members, replace part roots or cannot preserve source XML, including calculation settings in indented content, are refused",
    ),
    operation_gap(
        "batch",
        "cell",
        "coalescing",
        "consecutive direct cell value, text, clear and formula sets share one leaf edit; style, merge, range and query sets and every other verb close the run",
    ),
];

const _: () = {
    let mut index = 0;
    while index < WRITE_GAPS.len() {
        assert!(crate::node::spec::gap_valid(&WRITE_GAPS[index]));
        index += 1;
    }
};

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn capability_projections_keep_the_read_order() {
        let cell = capability_props("cell").unwrap_or_default();
        assert_eq!(cell[0].name, "type");
        for key in ["type", "value", "formula"] {
            let prop = cell.iter().find(|p| p.name == key).unwrap();
            assert!(prop.access.get && prop.access.set && prop.access.add);
        }
        let range = capability_props("range").unwrap_or_default();
        assert!(range[0].access.set && range[0].access.get);
    }
}
