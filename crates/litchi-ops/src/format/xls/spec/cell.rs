//! XLS cell properties and write capabilities.

use super::{SHARED_CELL_PROPS, same_name, write_only};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{Tokens, ValueType};

/// The cell properties projected by the native BIFF reader: the type, the
/// rendered formula text (without its leading `=`) and its cached result, the
/// blank fact, and the cell XF's font, fill, border, alignment, protection
/// and number format.  Formatting keys report only non-default values.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellKey {
    Type,
    Formula,
    CachedValue,
    Evaluated,
    ArrayFormula,
    ArrayRef,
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
    Merge,
    MergeAnchor,
    QuotePrefix,
    Runs,
}

/// Each [`CellKey`] with its shared workbook property name, in table order.
static CELL_KEYS: [(CellKey, &str); 49] = [
    (CellKey::Type, "type"),
    (CellKey::Formula, "formula"),
    (CellKey::CachedValue, "cachedValue"),
    (CellKey::Evaluated, "evaluated"),
    (CellKey::ArrayFormula, "arrayformula"),
    (CellKey::ArrayRef, "arrayref"),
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
    (CellKey::Merge, "merge"),
    (CellKey::MergeAnchor, "mergeAnchor"),
    (CellKey::QuotePrefix, "quotePrefix"),
    (CellKey::Runs, "runs"),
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

pub(in crate::format::xls) static LINK_TABLE: Table<CellKey, 3, 2> = Table::new(
    [
        Entry {
            spec: PropSpec::new("link", ValueType::Text),
            access: Access::SetAndAdd(CellKey::Link),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: PropSpec::new("tooltip", ValueType::Text),
            access: Access::SetAndAdd(CellKey::Tooltip),
            constraint: Constraint::None,
            clear: true,
        },
        Entry {
            spec: PropSpec::new("display", ValueType::Text),
            access: Access::SetAndAdd(CellKey::Display),
            constraint: Constraint::None,
            clear: true,
        },
    ],
    [
        Alias {
            name: "screentip",
            entry: 1,
        },
        Alias {
            name: "url",
            entry: 0,
        },
    ],
);

pub(in crate::format::xls) fn has_link(props: &crate::Props<'_>) -> bool {
    props
        .iter()
        .any(|(key, _)| LINK_TABLE.lookup(key.as_str()).is_some())
}

const fn cell_props() -> [PropSpec; CELL_KEYS.len()] {
    let mut props = [PropSpec::new("", ValueType::Text); CELL_KEYS.len()];
    let mut index = 0;
    while index < CELL_KEYS.len() {
        props[index] = match CELL_KEYS[index].0 {
            CellKey::Runs => PropSpec::new("runs", ValueType::Text),
            CellKey::Link => LINK_TABLE.readable()[0],
            CellKey::Tooltip => LINK_TABLE.readable()[1],
            CellKey::Display => LINK_TABLE.readable()[2],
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
    Type,
    Clear,
    Reference,
    Shift,
    QuotePrefix,
    Merge,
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
    Runs,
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

pub(crate) static CELL_WRITE_TABLE: Table<CellSetter, 49, 7> = Table::new(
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
        Entry {
            spec: write_only("shift", ValueType::Text),
            access: Access::Add(CellSetter::Shift),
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
        format_entry("quotePrefix", CellSetter::QuotePrefix, true),
        Entry {
            spec: PropSpec::new("runs", ValueType::Text),
            access: Access::SetAndAdd(CellSetter::Runs),
            constraint: Constraint::None,
            clear: false,
        },
        crate::format::workbook::cell_type::assignment(CellSetter::Type),
        Entry {
            spec: write_only("arrayformula", ValueType::Text),
            access: Access::SetAndAdd(CellSetter::Formula),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("merge", ValueType::Scalar),
            access: Access::SetAndAdd(CellSetter::Merge),
            constraint: Constraint::None,
            clear: true,
        },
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
            entry: 37,
        },
        Alias {
            name: "textrotation",
            entry: 37,
        },
        Alias {
            name: "alignment.rotation",
            entry: 37,
        },
        Alias {
            name: "readingorder",
            entry: 38,
        },
        Alias {
            name: "dir",
            entry: 38,
        },
    ],
);

/// Read-schema projection of the cell write registry.  The native node keeps
/// using [`CELL_PROPS`]; this slice is for mutation admission and capability
/// introspection only.
pub(crate) static CELL_WRITE_PROPS: &[PropSpec] = &CELL_WRITE_TABLE.readable();

/// Capability projection for cells: readable native properties followed by
/// the write-only assignment and placement keys. Keeping this separate from
/// [`CELL_PROPS`] prevents a write-only key from becoming queryable or being
/// emitted by the read node view.
const fn cell_capability_array() -> [PropSpec; CELL_PROPS.len() + 9] {
    // The first nine entries are write-only.
    let mut props = [PropSpec::new("", ValueType::Text); CELL_PROPS.len() + 9];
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
    let assignments = props.split_at_mut(CELL_PROPS.len()).1;
    assignments.copy_from_slice(CELL_WRITE_PROPS.split_at(9).0);
    // An explicit result rectangle can accompany an array or TABLE set.
    assignments[3].access.set = true;
    props
}

pub(crate) static CELL_CAPABILITY_PROPS: &[PropSpec] = &cell_capability_array();
