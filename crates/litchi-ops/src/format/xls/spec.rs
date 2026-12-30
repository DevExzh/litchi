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
use crate::value::{Length, Tokens, ValueType};
pub(crate) use workbook::{
    CELL_PROPS as SHARED_CELL_PROPS, ColumnKey, Kind, NAMED_RANGE_PROPS, NamedRangeKey, RowKey,
    SheetKey, WorkbookKey,
};

mod cell;
pub(crate) use cell::{CELL_CAPABILITY_PROPS, CELL_PROPS, CELL_WRITE_TABLE, CellKey, CellSetter};
pub(super) use cell::{LINK_TABLE, has_link};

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
    PropSpec::new("autoFilter", ValueType::Text),
    PropSpec::new("defaultRowHeight", ROW_PROPS[0].ty),
    PropSpec::new("defaultColWidth", ValueType::Number),
    PropSpec::new("evenHeader", ValueType::Text),
    PropSpec::new("evenFooter", ValueType::Text),
    PropSpec::new("firstHeader", ValueType::Text),
    PropSpec::new("firstFooter", ValueType::Text),
    PropSpec::new("header.left", ValueType::Text),
    PropSpec::new("header.center", ValueType::Text),
    PropSpec::new("header.right", ValueType::Text),
    PropSpec::new("footer.left", ValueType::Text),
    PropSpec::new("footer.center", ValueType::Text),
    PropSpec::new("footer.right", ValueType::Text),
    PropSpec::new("evenHeader.left", ValueType::Text),
    PropSpec::new("evenHeader.center", ValueType::Text),
    PropSpec::new("evenHeader.right", ValueType::Text),
    PropSpec::new("evenFooter.left", ValueType::Text),
    PropSpec::new("evenFooter.center", ValueType::Text),
    PropSpec::new("evenFooter.right", ValueType::Text),
    PropSpec::new("firstHeader.left", ValueType::Text),
    PropSpec::new("firstHeader.center", ValueType::Text),
    PropSpec::new("firstHeader.right", ValueType::Text),
    PropSpec::new("firstFooter.left", ValueType::Text),
    PropSpec::new("firstFooter.center", ValueType::Text),
    PropSpec::new("firstFooter.right", ValueType::Text),
];

const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access = ReadAccess {
        get: false,
        set: false,
        add: false,
    };
    spec
}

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
pub(super) const AUTO_FILTER: usize = 15;
pub(super) const ROW_HEIGHT: usize = 16;
pub(super) const COL_WIDTH: usize = 17;
pub(super) const ALTERNATE: usize = 18;
pub(super) const SECTIONS: usize = 22;

const fn page_entry(index: usize) -> Entry<SheetSetter> {
    Entry {
        spec: if index == SHEET_PROPS.len() {
            write_only("password", ValueType::Text)
        } else {
            SHEET_PROPS[index]
        },
        access: if index == TAB_COLOR || index == AUTO_FILTER {
            Access::SetAndAdd(SheetSetter::Page(index))
        } else {
            Access::Set(SheetSetter::Page(index))
        },
        constraint: match index {
            ROW_HEIGHT => Constraint::Length {
                min: Length::from_twips(1),
                max: Length::from_twips(8179),
            },
            COL_WIDTH => Constraint::Number {
                min: 1.0 / 256.0,
                max: 255.0,
            },
            _ => Constraint::None,
        },
        clear: !matches!(index, ROW_HEIGHT | COL_WIDTH),
    }
}

// Gridlines and headings are read-only. Password is write-only.
const SHEET_WRITES: usize = SHEET_PROPS.len() - 1;
pub(crate) static SHEET_WRITE_TABLE: Table<SheetSetter, SHEET_WRITES, 2> = {
    let view = [
        Entry {
            spec: PropSpec::new("name", ValueType::Text),
            access: Access::SetAndAdd(SheetSetter::Name),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: workbook::SHEET_PROPS[1],
            access: Access::SetAndAdd(SheetSetter::Hidden),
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
    ];
    let mut entries = [page_entry(SHEET_PROPS.len()); SHEET_WRITES];
    let mut i = 0;
    while i < view.len() {
        entries[i] = view[i];
        i += 1;
    }
    while i + 1 < SHEET_WRITES {
        entries[i] = page_entry(i + 2);
        i += 1;
    }
    Table::new(
        entries,
        [
            Alias {
                name: "zoomscale",
                entry: 3,
            },
            Alias {
                name: "defaultColumnWidth",
                entry: COL_WIDTH - 2,
            },
        ],
    )
};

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

pub(super) static RANGE_PROPS: &[PropSpec] = &[Entry {
    spec: PropSpec::new("merge", ValueType::Bool),
    access: Access::Set(()),
    constraint: Constraint::None,
    clear: true,
}
.readable()];

/// A range broadcasts these assignments to its cells. Only merge
/// has a single value to read for the entire rectangle.
const fn range_format(name: &'static str) -> PropSpec {
    let mut i = 0;
    while i < cell::CELL_WRITE_PROPS.len() {
        let mut prop = cell::CELL_WRITE_PROPS[i];
        if same_name(prop.name, name) {
            prop.access.add = false;
            prop.access.get = false;
            return prop;
        }
        i += 1;
    }
    panic!("missing XLS range format")
}

static RANGE_CAPABILITIES: &[PropSpec] = &[
    RANGE_PROPS[0],
    range_format("font.bold"),
    range_format("fill"),
    range_format("numberformat"),
    range_format("alignment.horizontal"),
    range_format("value"),
    PropSpec {
        ty: ValueType::Token(&crate::format::workbook::cell_type::XLS_TYPES),
        ..range_format("type")
    },
];

/// Sheet read properties with their corresponding mutation flags.
const fn sheet_capability_array() -> [PropSpec; SHEET_PROPS.len() + 2] {
    let mut props = [PropSpec::new("", ValueType::Text); SHEET_PROPS.len() + 2];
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
    let mut merge = RANGE_PROPS[0];
    merge.ty = ValueType::Scalar;
    merge.access.get = false;
    props[SHEET_PROPS.len() + 1] = merge;
    props[SHEET_PROPS.len()] = SHEET_WRITE_PROPS[SHEET_WRITE_PROPS.len() - 1];
    props
}

pub(crate) static SHEET_CAPABILITY_PROPS: &[PropSpec] = &sheet_capability_array();

pub(crate) use super::feature_write::workbook::{
    PROPS as WORKBOOK_PROPS, TABLE as WORKBOOK_WRITE_TABLE,
};

/// Row and column layout read through the eager reader's `Row` and `ColInfo`
/// projection (a source-backed workbook materializes it on first use).
pub(crate) use workbook::ROW_PROPS;

mod layout;
pub(super) use layout::{AUTOFIT, COLS, COLUMN_FORMAT};
pub(crate) use layout::{COLUMN_ALIASES, COLUMN_PROPS};
use layout::{COLUMN_CAPABILITY_PROPS, ROW_CAPABILITY_PROPS};
pub(crate) use layout::{COLUMN_WRITE_TABLE, LayoutSetter, ROW_WRITE_TABLE};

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
    Comment,
}

pub(super) static NAME_TABLE: Table<NameSetter, 4, 0> = Table::new(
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
            access: Access::SetAndAdd(NameSetter::Scope),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: NAMED_RANGE_PROPS[3],
            access: Access::SetAndAdd(NameSetter::Comment),
            constraint: Constraint::None,
            clear: true,
        },
    ],
    [],
);
static NAME_CAPABILITIES: [PropSpec; 5] = merged(NAMED_RANGE_PROPS, &NAME_TABLE.readable());

/// The capability projection of one element's properties, when it differs
/// from the read table.
pub(crate) fn capability_props(element: &str) -> Option<&'static [PropSpec]> {
    match element {
        "workbook" => Some(WORKBOOK_PROPS),
        "namedrange" => Some(&NAME_CAPABILITIES),
        "cell" => Some(CELL_CAPABILITY_PROPS),
        "range" => Some(RANGE_CAPABILITIES),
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
    with_props(&workbook::SPEC.elements[3], RANGE_PROPS),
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
        &crate::format::equation::projection::<{ super::features::EQUATION_PROPS.len() }>(
            litchi_core::FileFormat::Xls,
            super::features::EQUATION_PROPS,
        ),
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
            reason: "Row predicates cannot use header names, so query cells by column instead.",
        },
        GapSpec {
            subject: Subject::OperationWire {
                verb: "get",
                element: "cell",
                context: "non-worksheet-tab",
            },
            code: Code::UnsupportedCapability,
            follow_up: "not supported yet",
            reason: "Chart and macro tabs have no worksheet grid, so select an ordinary worksheet to read cells.",
        },
    ],
};

check_format_spec!(SPEC);

/// Elements whose properties the unified XLS writer sets (the worksheet
/// features included).
pub(crate) const SETTABLE: &[&str] = &[
    "table",
    "workbook",
    "chart",
    "series",
    "axis",
    "namedrange",
    "cell",
    "range",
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
    "table",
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
    "table",
    "namedrange",
    "cell",
    "pivottable",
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
    code: Code,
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
        code,
        follow_up,
        reason,
    }
}

/// Write families that remain element- or property-level gaps.  The integrated
/// verbs are listed by [`SETTABLE`], [`ADDABLE`] and [`REMOVABLE`]; these rows
/// keep the remaining families visible so a format-level report never implies
/// more than the adapter implements.
pub(crate) static WRITE_GAPS: [GapSpec; 10] = [
    crate::format::workbook::rule_formula::gap("conditionalFormatting"),
    crate::format::workbook::rule_formula::gap("dataValidation"),
    operation_gap(
        Code::PathNotFound,
        "get",
        "metadata",
        "path-read",
        "File::metadata()",
        "Use File::metadata() to read properties because get treats /metadata as a sheet name.",
    ),
    operation_gap(
        Code::UnsupportedCapability,
        "remove",
        "cell",
        "native-dependency-closure",
        "XLS dependency-complete cell removal",
        "A formula cell cannot be removed independently, so replace its value or edit the formula in Excel.",
    ),
    operation_gap(
        Code::InvalidValue,
        "set",
        "cell",
        "non-scalar-properties",
        "XLS extended cell formatting",
        "Font colors outside the workbook palette cannot be applied, so choose a palette color.",
    ),
    operation_gap(
        Code::UnsupportedCapability,
        "set",
        "cell",
        "existing-formula-cells",
        "XLS dependency-aware formula replacement",
        "Shared, array and data table formulas cannot be edited one cell at a time, so change the whole group in Excel.",
    ),
    operation_gap(
        Code::UnsupportedCapability,
        "set",
        "cell",
        "native-dependency-closure",
        "XLS dependency-complete scalar replacement",
        "Cells on a tab without a worksheet grid cannot be changed, so select an ordinary worksheet.",
    ),
    operation_gap(
        Code::UnsupportedCapability,
        "remove",
        "sheet",
        "native-dependency-closure",
        "XLS pivot and embedded object removal",
        "Use Excel to remove sheets with pivot connections, embedded objects, shared drawing resources or unreadable name references.",
    ),
    operation_gap(
        Code::DocumentProtected,
        "move",
        "sheet",
        "native-dependency-closure",
        "Unlock the workbook structure or stop sharing the workbook.",
        "A protected or shared workbook cannot be reordered, so unlock its structure or stop sharing it first.",
    ),
    operation_gap(
        Code::UnsupportedCapability,
        "add",
        "row",
        "native-dependency-closure",
        "XLS formula and name rewriting for axis shifts",
        "Row insertion cannot shift every formula or internal link, so remove dependent links or insert the row in Excel.",
    ),
];

const _: () = {
    let mut index = 0;
    while index < WRITE_GAPS.len() {
        assert!(crate::node::spec::gap_valid(&WRITE_GAPS[index]));
        index += 1;
    }
};
