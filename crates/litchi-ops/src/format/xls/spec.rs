//! XLS workbook vocabulary and capability table.
//!
//! The legacy BIFF owner currently exposes the workbook, ordinary worksheet
//! tabs, sparse cells, rows, columns and ranges.  The remaining shared
//! workbook vocabulary is kept in the table as explicit capability gaps so a
//! query never silently manufactures a node for a feature the native owner
//! does not project.

use crate::error::Code;
use crate::format::workbook::spec as workbook;
use crate::node::spec::{
    Access as ReadAccess, ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec,
};
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{Tokens, ValueType};
pub(crate) use workbook::{
    CELL_PROPS as SHARED_CELL_PROPS, ColumnKey, Kind, NAMED_RANGE_PROPS, NamedRangeKey, RowKey,
    SheetKey, WORKBOOK_PROPS as SHARED_WORKBOOK_PROPS, WorkbookKey,
};

static DIRECTION: Tokens = Tokens::new("sheet direction", &["ltr", "rtl"], &[]);
pub(crate) static SHEET_PROPS: &[PropSpec] = &[
    workbook::SHEET_PROPS[0],
    workbook::SHEET_PROPS[1],
    workbook::SHEET_PROPS[2],
    PropSpec::new("freeze", ValueType::Text),
    PropSpec::new("protect", ValueType::Bool),
    PropSpec::new("zoom", ValueType::Int),
    PropSpec::new("direction", ValueType::Token(&DIRECTION)),
    PropSpec::new("gridlines", ValueType::Bool),
    PropSpec::new("headings", ValueType::Bool),
    PropSpec::new("printArea", ValueType::Text),
    PropSpec::new("printTitleRows", ValueType::Text),
    PropSpec::new("printTitleCols", ValueType::Text),
    PropSpec::new("header", ValueType::Text),
    PropSpec::new("footer", ValueType::Text),
    PropSpec::new(
        "tabColor",
        ValueType::Color(crate::value::ColorContext::Spreadsheet),
    ),
];

/// The cell properties projected by the native BIFF reader: the type, the
/// rendered formula text (without its leading `=`) and its cached result, the
/// blank fact, and the cell XF's font, fill, border, alignment, protection
/// and number format.  Formatting keys report only non-default values.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellKey {
    Type,
    Formula,
    CachedValue,
    Empty,
    Bold,
    Italic,
    Strike,
    Subscript,
    Superscript,
    Underline,
    FontColor,
    FontSize,
    FontName,
    Fill,
    FillPattern,
    FillBg,
    BorderLeft,
    BorderRight,
    BorderTop,
    BorderBottom,
    BorderLeftColor,
    BorderRightColor,
    BorderTopColor,
    BorderBottomColor,
    BorderDiagonalColor,
    BorderDiagonal,
    DiagonalUp,
    DiagonalDown,
    TextRotation,
    ReadingOrder,
    WrapText,
    Horizontal,
    Vertical,
    Indent,
    ShrinkToFit,
    Locked,
    FormulaHidden,
    NumFmtId,
    NumberFormat,
    Display,
    Link,
    Tooltip,
}

/// Each [`CellKey`] with its shared workbook property name, in table order.
static CELL_KEYS: [(CellKey, &str); 42] = [
    (CellKey::Type, "type"),
    (CellKey::Formula, "formula"),
    (CellKey::CachedValue, "cachedValue"),
    (CellKey::Empty, "empty"),
    (CellKey::Bold, "font.bold"),
    (CellKey::Italic, "font.italic"),
    (CellKey::Strike, "strike"),
    (CellKey::Subscript, "subscript"),
    (CellKey::Superscript, "superscript"),
    (CellKey::Underline, "underline"),
    (CellKey::FontColor, "font.color"),
    (CellKey::FontSize, "font.size"),
    (CellKey::FontName, "font.name"),
    (CellKey::Fill, "fill"),
    (CellKey::FillPattern, "fillPattern"),
    (CellKey::FillBg, "fillBg"),
    (CellKey::BorderLeft, "border.left"),
    (CellKey::BorderRight, "border.right"),
    (CellKey::BorderTop, "border.top"),
    (CellKey::BorderBottom, "border.bottom"),
    (CellKey::BorderLeftColor, "border.left.color"),
    (CellKey::BorderRightColor, "border.right.color"),
    (CellKey::BorderTopColor, "border.top.color"),
    (CellKey::BorderBottomColor, "border.bottom.color"),
    (CellKey::BorderDiagonalColor, "border.diagonal.color"),
    (CellKey::BorderDiagonal, "border.diagonal"),
    (CellKey::DiagonalUp, "border.diagonalUp"),
    (CellKey::DiagonalDown, "border.diagonalDown"),
    (CellKey::TextRotation, "alignment.textRotation"),
    (CellKey::ReadingOrder, "alignment.readingOrder"),
    (CellKey::WrapText, "alignment.wrapText"),
    (CellKey::Horizontal, "alignment.horizontal"),
    (CellKey::Vertical, "alignment.vertical"),
    (CellKey::Indent, "alignment.indent"),
    (CellKey::ShrinkToFit, "alignment.shrinkToFit"),
    (CellKey::Locked, "protection.locked"),
    (CellKey::FormulaHidden, "protection.hidden"),
    (CellKey::NumFmtId, "numFmtId"),
    (CellKey::NumberFormat, "numberformat"),
    (CellKey::Display, "display"),
    (CellKey::Link, "link"),
    (CellKey::Tooltip, "tooltip"),
];

impl CellKey {
    pub(crate) fn at(index: usize) -> Option<Self> {
        CELL_KEYS.get(index).map(|(key, _)| *key)
    }
}

/// The shared workbook cell property spec named `name`.
const fn shared_cell_prop(name: &str) -> PropSpec {
    let mut prop = workbook_cell_prop(name);
    if let ValueType::Token(tokens) = prop.ty
        && same_name(tokens.name(), "border style")
    {
        prop.ty = ValueType::Token(&BORDER_LINE);
    }
    prop
}

const fn workbook_cell_prop(name: &str) -> PropSpec {
    let mut index = 0;
    while index < SHARED_CELL_PROPS.len() {
        if same_name(SHARED_CELL_PROPS[index].name, name) {
            return SHARED_CELL_PROPS[index];
        }
        index += 1;
    }
    panic!("XLS cell key is not a shared workbook cell property")
}

pub(super) const LINK_TABLE: Table<CellKey, 2, 0> = Table::new(
    [
        Entry {
            spec: PropSpec::new("link", ValueType::Text),
            access: Access::Set(CellKey::Link),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: PropSpec::new("tooltip", ValueType::Text),
            access: Access::Set(CellKey::Tooltip),
            constraint: Constraint::None,
            clear: true,
        },
    ],
    [],
);

pub(super) fn has_link(props: &crate::Props<'_>) -> bool {
    props
        .iter()
        .any(|(key, _)| LINK_TABLE.lookup(key.as_str()).is_some())
}

const fn cell_props() -> [PropSpec; CELL_KEYS.len()] {
    let mut props = [PropSpec::new("", ValueType::Text); CELL_KEYS.len()];
    let mut index = 0;
    while index < CELL_KEYS.len() {
        props[index] = match CELL_KEYS[index].0 {
            CellKey::Link => LINK_TABLE.readable()[0],
            CellKey::Tooltip => LINK_TABLE.readable()[1],
            _ => shared_cell_prop(CELL_KEYS[index].1),
        };
        index += 1;
    }
    props
}

pub(crate) static CELL_PROPS: &[PropSpec] = &cell_props();

/// Cell payload and XF assignments. A null value clears the existing cell.
/// The native edit checks whether a formula belongs to a shared group, an
/// array, or a data table before replacing its record group.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellSetter {
    Bold,
    Italic,
    Strike,
    Subscript,
    Superscript,
    Underline,
    FontName,
    FontSize,
    FontColor,
    NumberFormat,
    Locked,
    FormulaHidden,
    Value,
    Clear,
    Reference,
    Formula,
    Horizontal,
    Vertical,
    WrapText,
    Indent,
    ShrinkToFit,
    BorderLeft,
    BorderRight,
    BorderTop,
    BorderBottom,
    BorderAll,
    BorderAllColor,
    BorderColor(u8),
    BorderDiagonal,
    DiagonalUp,
    DiagonalDown,
    TextRotation,
    ReadingOrder,
    FillPattern,
    Fill,
    FillBg,
}

/// One XF-backed cell formatting setter.
const fn format_entry(name: &'static str, setter: CellSetter, clear: bool) -> Entry<CellSetter> {
    Entry {
        spec: shared_cell_prop(name),
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear,
    }
}

const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access = ReadAccess {
        get: false,
        set: false,
        add: false,
    };
    spec
}

// The shared read tokens omit the explicit line-removal token.
static BORDER_LINE: Tokens = Tokens::new("border style", &border_lines(), &[]);

const fn border_lines() -> [&'static str; 14] {
    let ValueType::Token(lines) = workbook_cell_prop("border.left").ty else {
        panic!("expected shared border styles")
    };
    let mut values = ["none"; 14];
    values.split_at_mut(13).0.copy_from_slice(lines.values());
    values
}

const fn aggregate(name: &'static str, setter: CellSetter) -> Entry<CellSetter> {
    let ty = match setter {
        CellSetter::BorderAll => ValueType::Token(&BORDER_LINE),
        _ => shared_cell_prop("border.left.color").ty,
    };
    Entry {
        spec: write_only(name, ty),
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear: true,
    }
}

pub(crate) static CELL_WRITE_TABLE: Table<CellSetter, 43, 7> = Table::new(
    [
        Entry {
            spec: write_only("value", ValueType::Scalar),
            access: Access::SetAndAdd(CellSetter::Value),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: write_only("clear", ValueType::Bool),
            access: Access::SetAndAdd(CellSetter::Clear),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: write_only("locked", ValueType::Bool),
            access: Access::SetAndAdd(CellSetter::Locked),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: write_only("ref", ValueType::Text),
            access: Access::Add(CellSetter::Reference),
            constraint: Constraint::None,
            clear: false,
        },
        aggregate("border", CellSetter::BorderAll),
        aggregate("border.all", CellSetter::BorderAll),
        aggregate("border.color", CellSetter::BorderAllColor),
        aggregate("border.all.color", CellSetter::BorderAllColor),
        Entry {
            spec: SHARED_CELL_PROPS[1],
            access: Access::SetAndAdd(CellSetter::Formula),
            constraint: Constraint::None,
            clear: false,
        },
        format_entry("font.bold", CellSetter::Bold, false),
        format_entry("font.italic", CellSetter::Italic, false),
        format_entry("strike", CellSetter::Strike, false),
        format_entry("subscript", CellSetter::Subscript, false),
        format_entry("superscript", CellSetter::Superscript, false),
        format_entry("underline", CellSetter::Underline, true),
        format_entry("font.name", CellSetter::FontName, false),
        Entry {
            constraint: Constraint::Length {
                min: crate::value::Length::from_twips(20),
                max: crate::value::Length::from_twips(8191),
            },
            ..format_entry("font.size", CellSetter::FontSize, false)
        },
        format_entry("font.color", CellSetter::FontColor, false),
        format_entry("numberformat", CellSetter::NumberFormat, true),
        format_entry("alignment.horizontal", CellSetter::Horizontal, false),
        format_entry("alignment.vertical", CellSetter::Vertical, false),
        format_entry("alignment.wrapText", CellSetter::WrapText, false),
        Entry {
            spec: shared_cell_prop("alignment.indent"),
            access: Access::SetAndAdd(CellSetter::Indent),
            constraint: Constraint::Int { min: 0, max: 15 },
            clear: false,
        },
        format_entry("alignment.shrinkToFit", CellSetter::ShrinkToFit, false),
        format_entry("border.left", CellSetter::BorderLeft, true),
        format_entry("border.right", CellSetter::BorderRight, true),
        format_entry("border.top", CellSetter::BorderTop, true),
        format_entry("border.bottom", CellSetter::BorderBottom, true),
        format_entry("border.left.color", CellSetter::BorderColor(0), true),
        format_entry("border.right.color", CellSetter::BorderColor(1), true),
        format_entry("border.top.color", CellSetter::BorderColor(2), true),
        format_entry("border.bottom.color", CellSetter::BorderColor(3), true),
        format_entry("border.diagonal.color", CellSetter::BorderColor(4), true),
        format_entry("border.diagonal", CellSetter::BorderDiagonal, true),
        format_entry("border.diagonalUp", CellSetter::DiagonalUp, true),
        format_entry("border.diagonalDown", CellSetter::DiagonalDown, true),
        Entry {
            constraint: Constraint::Int { min: 0, max: 255 },
            ..format_entry("alignment.textRotation", CellSetter::TextRotation, true)
        },
        format_entry("alignment.readingOrder", CellSetter::ReadingOrder, true),
        format_entry("fillPattern", CellSetter::FillPattern, false),
        format_entry("fill", CellSetter::Fill, false),
        format_entry("fillBg", CellSetter::FillBg, false),
        format_entry("protection.locked", CellSetter::Locked, false),
        format_entry("protection.hidden", CellSetter::FormulaHidden, false),
    ],
    [
        Alias {
            name: "text",
            entry: 0,
        },
        Alias {
            name: "address",
            entry: 3,
        },
        Alias {
            name: "rotation",
            entry: 36,
        },
        Alias {
            name: "textrotation",
            entry: 36,
        },
        Alias {
            name: "alignment.rotation",
            entry: 36,
        },
        Alias {
            name: "readingorder",
            entry: 37,
        },
        Alias {
            name: "dir",
            entry: 37,
        },
    ],
);

/// Read-schema projection of the cell write registry.  The native node keeps
/// using [`CELL_PROPS`]; this slice is for mutation admission and capability
/// introspection only.
pub(crate) static CELL_WRITE_PROPS: &[PropSpec] = &CELL_WRITE_TABLE.readable();

/// Worksheet names, tab visibility and view settings.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SheetSetter {
    Name,
    Hidden,
    Visibility,
    Zoom,
    Direction,
    Freeze,
    Page(usize),
}

pub(super) const TAB_COLOR: usize = 14;

const fn page_entry(index: usize) -> Entry<SheetSetter> {
    Entry {
        spec: if index == SHEET_PROPS.len() {
            write_only("password", ValueType::Text)
        } else {
            SHEET_PROPS[index]
        },
        access: if index == TAB_COLOR {
            Access::SetAndAdd(SheetSetter::Page(index))
        } else {
            Access::Set(SheetSetter::Page(index))
        },
        constraint: Constraint::None,
        clear: true,
    }
}

pub(crate) static SHEET_WRITE_TABLE: Table<SheetSetter, 14, 1> = Table::new(
    [
        Entry {
            spec: PropSpec::new("name", ValueType::Text),
            access: Access::SetAndAdd(SheetSetter::Name),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: workbook::SHEET_PROPS[1],
            access: Access::Set(SheetSetter::Hidden),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: workbook::SHEET_PROPS[2],
            access: Access::Set(SheetSetter::Visibility),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: SHEET_PROPS[5],
            access: Access::Set(SheetSetter::Zoom),
            constraint: Constraint::Int { min: 10, max: 400 },
            clear: false,
        },
        Entry {
            spec: SHEET_PROPS[6],
            access: Access::Set(SheetSetter::Direction),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: SHEET_PROPS[3],
            access: Access::Set(SheetSetter::Freeze),
            constraint: Constraint::None,
            clear: true,
        },
        page_entry(4),
        page_entry(9),
        page_entry(10),
        page_entry(11),
        page_entry(12),
        page_entry(13),
        page_entry(TAB_COLOR),
        page_entry(SHEET_PROPS.len()),
    ],
    [Alias {
        name: "zoomscale",
        entry: 3,
    }],
);

pub(crate) const SHEET_WRITE_PROPS: &[PropSpec] = &SHEET_WRITE_TABLE.readable();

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

/// Capability projection for cells: readable native properties followed by
/// the write-only assignment and placement keys. Keeping this separate from
/// [`CELL_PROPS`] prevents a write-only key from becoming queryable or being
/// emitted by the read node view.
const fn cell_capability_array() -> [PropSpec; CELL_PROPS.len() + 8] {
    // The first eight entries are write-only.
    let mut props = [PropSpec::new("", ValueType::Text); CELL_PROPS.len() + 8];
    let mut index = 0;
    while index < CELL_PROPS.len() {
        let mut prop = CELL_PROPS[index];
        let mut write_index = 0;
        while write_index < CELL_WRITE_PROPS.len() {
            let write = CELL_WRITE_PROPS[write_index];
            if same_name(prop.name, write.name) {
                prop.access.set = write.access.set;
                prop.access.add = write.access.add;
                prop.admission = write.admission;
            }
            write_index += 1;
        }
        props[index] = prop;
        index += 1;
    }
    props
        .split_at_mut(CELL_PROPS.len())
        .1
        .copy_from_slice(CELL_WRITE_PROPS.split_at(8).0);
    props
}

pub(crate) static CELL_CAPABILITY_PROPS: &[PropSpec] = &cell_capability_array();

/// Sheet read properties with their corresponding mutation flags.
const fn sheet_capability_array() -> [PropSpec; SHEET_PROPS.len() + 1] {
    let mut props = [PropSpec::new("", ValueType::Text); SHEET_PROPS.len() + 1];
    let mut index = 0;
    while index < SHEET_PROPS.len() {
        let mut prop = SHEET_PROPS[index];
        let mut write_index = 0;
        while write_index < SHEET_WRITE_PROPS.len() {
            let write = SHEET_WRITE_PROPS[write_index];
            if same_name(prop.name, write.name) {
                prop.access.set = write.access.set;
                prop.access.add = write.access.add;
                prop.admission = write.admission;
            }
            write_index += 1;
        }
        props[index] = prop;
        index += 1;
    }
    props[SHEET_PROPS.len()] = SHEET_WRITE_PROPS[SHEET_WRITE_PROPS.len() - 1];
    props
}

pub(crate) static SHEET_CAPABILITY_PROPS: &[PropSpec] = &sheet_capability_array();

/// The source-backed owner does not project the workbook window's active tab.
pub(crate) static WORKBOOK_PROPS: &[PropSpec] = &[
    SHARED_WORKBOOK_PROPS[0],
    SHARED_WORKBOOK_PROPS[1],
    SHARED_WORKBOOK_PROPS[2],
    SHARED_WORKBOOK_PROPS[3],
    SHARED_WORKBOOK_PROPS[4],
    SHARED_WORKBOOK_PROPS[5],
    SHARED_WORKBOOK_PROPS[6],
    SHARED_WORKBOOK_PROPS[7],
    SHARED_WORKBOOK_PROPS[8],
    SHARED_WORKBOOK_PROPS[9],
    SHARED_WORKBOOK_PROPS[10],
];

const fn workbook_entry(key: WorkbookKey) -> Entry<WorkbookKey> {
    Entry {
        spec: WORKBOOK_PROPS[key as usize],
        access: Access::Set(key),
        constraint: Constraint::None,
        clear: !matches!(key, WorkbookKey::Date1904),
    }
}

pub(super) static WORKBOOK_WRITE_TABLE: Table<WorkbookKey, 9, 0> = Table::new(
    [
        workbook_entry(WorkbookKey::Title),
        workbook_entry(WorkbookKey::Author),
        workbook_entry(WorkbookKey::Subject),
        workbook_entry(WorkbookKey::Keywords),
        workbook_entry(WorkbookKey::Description),
        workbook_entry(WorkbookKey::Category),
        workbook_entry(WorkbookKey::LastModifiedBy),
        workbook_entry(WorkbookKey::RevisionNumber),
        workbook_entry(WorkbookKey::Date1904),
    ],
    [],
);

static WORKBOOK_CAPABILITIES: [PropSpec; WORKBOOK_PROPS.len()] =
    merged(WORKBOOK_PROPS, &WORKBOOK_WRITE_TABLE.readable());

/// Row and column layout read through the eager reader's `Row` and `ColInfo`
/// projection (a source-backed workbook materializes it on first use).
pub(crate) use workbook::{COLUMN_PROPS, ROW_PROPS};

/// Row assignments: height (points, written as twips) and hidden.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RowSetter {
    Height,
    Hidden,
}

pub(crate) const ROW_WRITE_TABLE: Table<RowSetter, 2, 0> = Table::new(
    [
        Entry {
            spec: ROW_PROPS[0],
            access: Access::Set(RowSetter::Height),
            constraint: Constraint::Length {
                min: crate::value::Length::from_points(0),
                max: crate::value::Length::from_points(409),
            },
            clear: false,
        },
        Entry {
            spec: ROW_PROPS[1],
            access: Access::Set(RowSetter::Hidden),
            constraint: Constraint::None,
            clear: false,
        },
    ],
    [],
);

pub(crate) const ROW_WRITE_PROPS: &[PropSpec] = &ROW_WRITE_TABLE.readable();

/// Column assignments: width (characters, written as 1/256 character) and
/// hidden.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ColumnSetter {
    Width,
    Hidden,
}

pub(crate) const COLUMN_WRITE_TABLE: Table<ColumnSetter, 2, 0> = Table::new(
    [
        Entry {
            spec: COLUMN_PROPS[0],
            access: Access::Set(ColumnSetter::Width),
            constraint: Constraint::Number {
                min: 0.0,
                max: 255.0,
            },
            clear: false,
        },
        Entry {
            spec: COLUMN_PROPS[1],
            access: Access::Set(ColumnSetter::Hidden),
            constraint: Constraint::None,
            clear: false,
        },
    ],
    [],
);

pub(crate) const COLUMN_WRITE_PROPS: &[PropSpec] = &COLUMN_WRITE_TABLE.readable();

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
                prop.admission.clear = write[write_index].admission.clear;
            }
            write_index += 1;
        }
        props[index] = prop;
        index += 1;
    }
    props
}

#[derive(Clone, Copy, PartialEq)]
pub(super) enum NameSetter {
    Name,
    Ref,
    Scope,
}

pub(super) const NAME_TABLE: Table<NameSetter, 3, 0> = Table::new(
    [
        Entry {
            spec: NAMED_RANGE_PROPS[0],
            access: Access::SetAndAdd(NameSetter::Name),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: NAMED_RANGE_PROPS[1],
            access: Access::SetAndAdd(NameSetter::Ref),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: NAMED_RANGE_PROPS[2],
            access: Access::Add(NameSetter::Scope),
            constraint: Constraint::None,
            clear: false,
        },
    ],
    [],
);
static NAME_CAPABILITIES: [PropSpec; 5] = merged(NAMED_RANGE_PROPS, &NAME_TABLE.readable());

static ROW_CAPABILITY_PROPS: [PropSpec; 5] = merged(ROW_PROPS, ROW_WRITE_PROPS);
static COLUMN_CAPABILITY_PROPS: [PropSpec; 5] = merged(COLUMN_PROPS, COLUMN_WRITE_PROPS);

/// The capability projection of one element's properties, when it differs
/// from the read table.
pub(crate) fn capability_props(element: &str) -> Option<&'static [PropSpec]> {
    match element {
        "workbook" => Some(&WORKBOOK_CAPABILITIES),
        "namedrange" => Some(&NAME_CAPABILITIES),
        "cell" => Some(CELL_CAPABILITY_PROPS),
        "sheet" => Some(SHEET_CAPABILITY_PROPS),
        "row" => Some(&ROW_CAPABILITY_PROPS),
        "col" => Some(&COLUMN_CAPABILITY_PROPS),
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

static ACTIVE_TAB_GAP: GapSpec = property_gap(
    "workbook",
    "activeTab",
    "not supported yet",
    "the legacy XLS Package read bridge does not project the workbook window selection",
);
static EVALUATED_GAP: GapSpec = property_gap(
    "cell",
    "evaluated",
    "not supported yet",
    "the XLS adapter has no formula evaluator or stable cached-result admission flag",
);
static ARRAY_FORMULA_GAP: GapSpec = property_gap(
    "cell",
    "arrayformula",
    "not supported yet",
    "array-formula metadata is not projected by the Package read bridge",
);
static ARRAY_REF_GAP: GapSpec = property_gap(
    "cell",
    "arrayref",
    "not supported yet",
    "array-formula ranges are not projected by the Package read bridge",
);

static SLICER_GAP: GapSpec = gap(
    "slicer",
    "not supported yet",
    "legacy XLS slicers are not projected into unified nodes yet",
);
static SPARKLINE_GAP: GapSpec = gap(
    "sparkline",
    "not supported yet",
    "legacy XLS sparkline groups are not projected into unified nodes yet",
);
static OLE_GAP: GapSpec = gap(
    "ole",
    "not supported yet",
    "legacy XLS OLE objects are not projected into unified nodes yet",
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
    with_props(&workbook::SPEC.elements[3], &[]),
    with_props(&workbook::SPEC.elements[4], ROW_PROPS),
    with_props(&workbook::SPEC.elements[5], COLUMN_PROPS),
    with_props(&workbook::SPEC.elements[6], super::features::TABLE),
    with_props(&workbook::SPEC.elements[7], NAMED_RANGE_PROPS),
    with_props(&workbook::SPEC.elements[8], super::features::COMMENT_PROPS),
    with_props(&workbook::SPEC.elements[9], super::features::CHART),
    with_props(&workbook::SPEC.elements[10], super::features::SERIES),
    ElementSpec {
        identities: &["role"],
        ..with_props(&workbook::SPEC.elements[11], super::features::AXIS)
    },
    with_props(&workbook::SPEC.elements[12], super::features::PIVOT),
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
    with_props(&workbook::SPEC.elements[19], super::features::MERGE),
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
    with_props(&workbook::SPEC.elements[25], super::runs::PROPS),
    with_props(
        &workbook::SPEC.elements[26],
        super::features::EQUATION_PROPS,
    ),
    ElementSpec {
        ..workbook::SPEC.elements[27]
    },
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
            follow_up: "not supported yet",
            reason: "legacy XLS does not yet bind row predicate names to header columns",
        },
        GapSpec {
            subject: Subject::OperationWire {
                verb: "get",
                element: "cell",
                context: "non-worksheet-tab",
            },
            code: Code::UnsupportedCapability,
            follow_up: "not supported yet",
            reason: "chart and macro tabs retain catalog positions but do not expose ordinary worksheet cells",
        },
        GapSpec {
            subject: Subject::OperationWire {
                verb: "view",
                element: "workbook",
                context: "non-worksheet-content",
            },
            code: Code::UnsupportedCapability,
            follow_up: "not supported yet",
            reason: "text, outline and cell statistics cover ordinary worksheets; chart and macro payloads remain unprojected",
        },
        ACTIVE_TAB_GAP,
        EVALUATED_GAP,
        ARRAY_FORMULA_GAP,
        ARRAY_REF_GAP,
    ],
};

check_format_spec!(SPEC);

/// Elements whose properties the unified XLS writer sets (the worksheet
/// features included).
pub(crate) const SETTABLE: &[&str] = &[
    "workbook",
    "chart",
    "axis",
    "namedrange",
    "cell",
    "sheet",
    "row",
    "col",
    "comment",
    "hyperlink",
    "picture",
    "shape",
    "cf",
    "dataValidation",
    "autofilter",
    "rowbreak",
    "colbreak",
    "run",
    #[cfg(feature = "equation")]
    "equation",
];
/// Elements the unified XLS writer adds.
pub(crate) const ADDABLE: &[&str] = &[
    "cell",
    "namedrange",
    "sheet",
    "row",
    "col",
    "comment",
    "hyperlink",
    "picture",
    "shape",
    "cf",
    "dataValidation",
    "autofilter",
    "rowbreak",
    "colbreak",
    "run",
    #[cfg(feature = "equation")]
    "equation",
];
/// Elements the unified XLS writer removes.
pub(crate) const REMOVABLE: &[&str] = &[
    "cell",
    "sheet",
    "row",
    "col",
    "comment",
    "hyperlink",
    "picture",
    "shape",
    "cf",
    "dataValidation",
    "autofilter",
    "rowbreak",
    "colbreak",
    "run",
    "equation",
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
        code: Code::UnsupportedCapability,
        follow_up,
        reason,
    }
}

/// Write families that remain element- or property-level gaps.  The integrated
/// verbs are listed by [`SETTABLE`], [`ADDABLE`] and [`REMOVABLE`]; these rows
/// keep the remaining families visible so a format-level report never implies
/// more than the adapter implements.
pub(crate) static WRITE_GAPS: [GapSpec; 9] = [
    operation_gap(
        "get",
        "metadata",
        "path-read",
        "File::metadata(); /metadata node reads with the shared metadata vocabulary",
        "`set(\"/metadata\", ..)` writes the OLE document properties (root-metadata keys and custom.<name>); the path is set-only, and reads go through File::metadata()",
    ),
    operation_gap(
        "remove",
        "cell",
        "native-dependency-closure",
        "XLS dependency-complete cell removal",
        "formula cells and unrepresented range or drawing dependencies remain refused",
    ),
    operation_gap(
        "set",
        "cell",
        "non-scalar-properties",
        "XLS extended cell formatting",
        "font and number format changes require stored cells with ordinary XFs, plain text for font changes, and room for private resources. Colors must match the workbook palette.",
    ),
    operation_gap(
        "set",
        "cell",
        "existing-formula-cells",
        "XLS dependency-aware formula replacement",
        "shared, array and data-table formula members require a group edit; new formulas use the BIFF8 cell formula tokenizer",
    ),
    operation_gap(
        "set",
        "cell",
        "native-dependency-closure",
        "XLS dependency-complete scalar replacement",
        "scalar replacements require an unambiguous cell and a supported row-block layout",
    ),
    operation_gap(
        "remove",
        "sheet",
        "native-dependency-closure",
        "XLS dependency-closing tab removal",
        "one ordinary worksheet per call; tabs that an internal 3-D reference range, a sheet-scoped name, a pivot data connection, a drawing or a pivot view still uses are refused, as are the last tab, the last visible tab, chart/macro tabs and macro-bearing or structure-protected workbooks",
    ),
    operation_gap(
        "move",
        "sheet",
        "native-dependency-closure",
        "XLS 3-D range rewriting",
        "tab order changes that would make an internal 3-D reference range noncontiguous, or that a protected or shared workbook structure forbids, are refused; cells, rows and columns do not move",
    ),
    operation_gap(
        "set",
        "row",
        "outline-and-defaults",
        "XLS outline and default-layout setters",
        "row height and hidden and column width and hidden are written; outline level, collapsed state, clearing a custom size and worksheet default sizes are read-only",
    ),
    operation_gap(
        "add",
        "row",
        "native-dependency-closure",
        "XLS formula and name rewriting for axis shifts",
        "row and column insertion requires an explicit position and takes no properties; workbooks whose formulas, names, tables or array/shared formulas the native axis shift cannot rewrite are refused, and deletion is limited to empty rows and columns",
    ),
];

const _: () = {
    let mut index = 0;
    while index < WRITE_GAPS.len() {
        assert!(crate::node::spec::gap_valid(&WRITE_GAPS[index]));
        index += 1;
    }
};
