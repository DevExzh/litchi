//! The XLSB specialization of the shared workbook capability vocabulary.
//!
//! XLSB and XLSX use the same semantic element and property keys.  Their
//! leaves do not have the same deferred parts, however, so the capability
//! report keeps an XLSB-local table with the shared elements and properties
//! and replaces the XLSX-specific gap explanations.  Keeping the table local
//! also gives the XLSB resolver a place to add a binary-only gap without
//! changing the XLSX report.

use crate::error::Code;
use crate::format::workbook::{settings, spec as workbook};
use crate::node::spec::{ElementSpec, FormatSpec, GapSpec, PropSpec, Subject, check_format_spec};
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{ColorContext, Length, LengthSpec, Tokens, ValueType};

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum BookSetting {
    Date1904,
    Mode,
    Switch(litchi_xlsb::calc::Opts),
    Count,
    Delta,
    /// A theme colour, in the order of the theme editor.
    ThemeColor(usize),
    /// A heading or body typeface, in the order of the theme editor.
    ThemeFont(usize),
    FilterPrivacy,
    ShowObjects,
    LockStructure,
    LockWindows,
}

const fn workbook_setting(
    index: usize,
    setter: BookSetting,
    constraint: Constraint,
) -> Entry<BookSetting> {
    Entry {
        spec: WORKBOOK_READ_PROPS[index],
        access: Access::Set(setter),
        constraint,
        clear: false,
    }
}

/// Where the theme values start in the workbook property table.
pub(super) const THEME_START: usize = settings::WORKBOOK_PROPS.len();
pub(super) const FLAG_START: usize = THEME_START + settings::THEME_PROPS.len();
const WORKBOOK_COUNT: usize = FLAG_START + settings::FLAG_PROPS.len();

const WORKBOOK_READ_PROPS: [PropSpec; WORKBOOK_COUNT] = {
    let mut props = [PropSpec::new("", ValueType::Text); WORKBOOK_COUNT];
    let mut i = 0;
    while i < WORKBOOK_COUNT {
        props[i] = if i < THEME_START {
            settings::WORKBOOK_PROPS[i]
        } else if i < FLAG_START {
            settings::THEME_PROPS[i - THEME_START]
        } else {
            settings::FLAG_PROPS[i - FLAG_START]
        };
        i += 1;
    }
    props
};

const fn theme_color(slot: usize) -> Entry<BookSetting> {
    workbook_setting(
        THEME_START + slot,
        BookSetting::ThemeColor(slot),
        Constraint::None,
    )
}

const fn theme_font(slot: usize) -> Entry<BookSetting> {
    workbook_setting(
        THEME_START + 12 + slot,
        BookSetting::ThemeFont(slot),
        Constraint::Chars { max: 256 },
    )
}

const DATE: usize = WorkbookKey::Date1904 as usize;
const MODE: usize = workbook::WORKBOOK_PROPS.len() + 1;
pub(crate) static WORKBOOK_TABLE: Table<BookSetting, 26, 7> = Table::new(
    [
        workbook_setting(DATE, BookSetting::Date1904, Constraint::None),
        workbook_setting(MODE, BookSetting::Mode, Constraint::None),
        workbook_setting(
            MODE + 1,
            BookSetting::Switch(litchi_xlsb::calc::Opts::ITERATE),
            Constraint::None,
        ),
        workbook_setting(
            MODE + 2,
            BookSetting::Count,
            Constraint::Int { min: 1, max: 32767 },
        ),
        workbook_setting(
            MODE + 3,
            BookSetting::Delta,
            Constraint::Number {
                min: 0.0,
                max: f64::MAX,
            },
        ),
        workbook_setting(
            MODE + 4,
            BookSetting::Switch(litchi_xlsb::calc::Opts::FULL_PRECISION),
            Constraint::None,
        ),
        theme_color(0),
        theme_color(1),
        theme_color(2),
        theme_color(3),
        theme_color(4),
        theme_color(5),
        theme_color(6),
        theme_color(7),
        theme_color(8),
        theme_color(9),
        theme_color(10),
        theme_color(11),
        theme_font(0),
        theme_font(1),
        theme_font(2),
        theme_font(3),
        workbook_setting(FLAG_START, BookSetting::FilterPrivacy, Constraint::None),
        workbook_setting(FLAG_START + 1, BookSetting::ShowObjects, Constraint::None),
        workbook_setting(FLAG_START + 2, BookSetting::LockStructure, Constraint::None),
        workbook_setting(FLAG_START + 3, BookSetting::LockWindows, Constraint::None),
    ],
    [
        Alias {
            name: "date1904",
            entry: 0,
        },
        Alias {
            name: "calcmode",
            entry: 1,
        },
        Alias {
            name: "iterate",
            entry: 2,
        },
        Alias {
            name: "filterprivacy",
            entry: 22,
        },
        Alias {
            name: "showobjects",
            entry: 23,
        },
        Alias {
            name: "lockstructure",
            entry: 24,
        },
        Alias {
            name: "lockwindows",
            entry: 25,
        },
    ],
);

pub(crate) static WORKBOOK_PROPS: &[PropSpec] = &{
    let mut props =
        crate::format::metadata::root_capability::<WORKBOOK_COUNT>(&WORKBOOK_READ_PROPS);
    let setters = WORKBOOK_TABLE.readable();
    let mut i = 0;
    while i < setters.len() {
        let mut j = 0;
        while !same_name(props[j].name, setters[i].name) {
            j += 1;
        }
        props[j] = setters[i];
        i += 1;
    }
    props
};

pub(crate) use workbook::{
    ColumnKey, Kind, ROW_PROPS, RowKey, SheetKey, TABLE_PROPS, TableKey, WorkbookKey,
};

use crate::format::workbook::dimensions::{self, COLUMN_CAPABILITY_PROPS};
pub(super) static ROW_WRITE_TABLE: Table<dimensions::Setter, 4, 2> =
    dimensions::rows(Length::from_twips(8192));
static ROW_CAPABILITY_PROPS: &[PropSpec] = &{
    let mut p = dimensions::row_props(&ROW_WRITE_TABLE);
    p[0].access.add = true;
    p[1].access.add = true;
    [
        p[0],
        p[1],
        p[2],
        p[3],
        p[4],
        p[5],
        super::feature_write::grid::COLS.readable(),
    ]
};

pub(super) static COLUMN_EXTRA: Table<(), 2, 2> = Table::new(
    [
        Entry {
            spec: PropSpec::new("numberformat", ValueType::Text),
            access: Access::Set(()),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: write_only("autofit", ValueType::Bool),
            access: Access::Set(()),
            constraint: Constraint::None,
            clear: false,
        },
    ],
    [
        Alias {
            name: "numfmt",
            entry: 0,
        },
        Alias {
            name: "format",
            entry: 0,
        },
    ],
);

pub(crate) static COLUMN_PROPS: &[PropSpec] = &{
    let p = COLUMN_CAPABILITY_PROPS;
    let [format, fit] = COLUMN_EXTRA.readable();
    let mut width = p[0];
    let mut hidden = p[1];
    let mut name = write_only("name", ValueType::Text);
    width.access.add = true;
    hidden.access.add = true;
    name.access.add = true;
    [width, hidden, p[2], p[3], p[4], format, fit, p[5], name]
};

pub(crate) static COLUMN_ALIASES: &[crate::registry::PropAlias] = &{
    let [group, outline] = dimensions::COLUMN_WRITE_TABLE.prop_aliases();
    let [numfmt, format] = COLUMN_EXTRA.prop_aliases();
    [group, outline, numfmt, format]
};

/// The XLSB sheet setter vocabulary, shared by coercion and capabilities.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SheetSetter {
    DuplicateFrom,
    Name,
    Hidden,
    Visibility,
}

pub(crate) const SHEET_WRITE_TABLE: Table<SheetSetter, 4, 0> = Table::new(
    [
        Entry {
            spec: PropSpec::new("name", ValueType::Text),
            access: Access::SetAndAdd(SheetSetter::Name),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("hidden", ValueType::Bool),
            access: Access::SetAndAdd(SheetSetter::Hidden),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("visibility", ValueType::Token(&workbook::VISIBILITY)),
            access: Access::SetAndAdd(SheetSetter::Visibility),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: write_only("duplicateFrom", ValueType::Int),
            access: Access::Add(SheetSetter::DuplicateFrom),
            constraint: Constraint::Int {
                min: 1,
                max: u32::MAX as i64,
            },
            clear: false,
        },
    ],
    [],
);

/// Read-schema projection of the XLSB sheet write registry.
pub(crate) const SHEET_WRITE_PROPS: &[PropSpec] = &SHEET_WRITE_TABLE.readable();

/// XLSB's cell setter vocabulary.
///
/// Payloads: the common scalar union (`value`), an explicit `clear: true`
/// (a null `value` is admitted through the registry's clear path and has the
/// same blank-cell meaning) and `formula` text, compiled by the leaf for
/// references within the sheet and stored for recalculation on open.
///
/// Formatting includes font attributes, protection, borders, number formats
/// and alignment. `border.all` sets the four outer sides.
///
/// On a patterned cell, `fill` reads and sets the foreground color.
/// `fill=null` resets that color to automatic and keeps the pattern and
/// background. Repeating the current `fillPattern` keeps both colors unless
/// replacements are supplied. Use `fillPattern=none` to remove the pattern.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellSetter {
    Value,
    Formula,
    Clear,
    Bold,
    Italic,
    Strike,
    Underline,
    FontName,
    FontSize,
    FontColor,
    Fill,
    BorderAll,
    BorderAllColor,
    BorderLeft,
    BorderLeftColor,
    BorderRight,
    BorderRightColor,
    BorderTop,
    BorderTopColor,
    BorderBottom,
    BorderBottomColor,
    NumberFormat,
    Horizontal,
    Vertical,
    WrapText,
    TextRotation,
    Indent,
    ShrinkToFit,
    ReadingOrder,
    Superscript,
    Subscript,
    Locked,
    FillPattern,
    FillBg,
    Diagonal,
    DiagonalColor,
    DiagonalUp,
    DiagonalDown,
    Type,
    Runs,
}

/// XLSB underline values: the binary font record keeps a single underline.
static XLSB_UNDERLINE: Tokens = Tokens::new(
    "underline",
    &["single", "none"],
    &[("false", 1), ("true", 0)],
);

/// XLSB border lines (`Blxf` styles 1–13) and `none`, which removes a line.
static XLSB_BORDER_LINE: Tokens = Tokens::new(
    "border style",
    &[
        "thin",
        "medium",
        "dashed",
        "dotted",
        "thick",
        "double",
        "hair",
        "mediumDashed",
        "dashDot",
        "mediumDashDot",
        "dashDotDot",
        "mediumDashDotDot",
        "slantDashDot",
        "none",
    ],
    &[],
);

const COLOR: ValueType = ValueType::Color(ColorContext::Spreadsheet);

const fn set(
    name: &'static str,
    ty: ValueType,
    setter: CellSetter,
    clear: bool,
) -> Entry<CellSetter> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear,
    }
}

const fn constrained(
    name: &'static str,
    ty: ValueType,
    setter: CellSetter,
    constraint: Constraint,
) -> Entry<CellSetter> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(setter),
        constraint,
        clear: false,
    }
}

const fn write_only_entry(
    name: &'static str,
    ty: ValueType,
    setter: CellSetter,
    clear: bool,
) -> Entry<CellSetter> {
    Entry {
        spec: write_only(name, ty),
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear,
    }
}

pub(crate) static CELL_WRITE_TABLE: Table<CellSetter, 40, 29> = Table::new(
    [
        write_only_entry("value", ValueType::Scalar, CellSetter::Value, true),
        constrained(
            "formula",
            ValueType::Text,
            CellSetter::Formula,
            Constraint::NotEmpty,
        ),
        write_only_entry("clear", ValueType::Bool, CellSetter::Clear, false),
        set("font.bold", ValueType::Bool, CellSetter::Bold, false),
        set("font.italic", ValueType::Bool, CellSetter::Italic, false),
        set("strike", ValueType::Bool, CellSetter::Strike, false),
        set(
            "underline",
            ValueType::Token(&XLSB_UNDERLINE),
            CellSetter::Underline,
            false,
        ),
        constrained(
            "font.name",
            ValueType::Text,
            CellSetter::FontName,
            Constraint::NotEmpty,
        ),
        constrained(
            "font.size",
            ValueType::Length(LengthSpec::FONT_SIZE),
            CellSetter::FontSize,
            Constraint::Length {
                min: Length::from_points(1),
                max: Length::from_points(409),
            },
        ),
        set("font.color", COLOR, CellSetter::FontColor, true),
        set("fill", COLOR, CellSetter::Fill, true),
        write_only_entry(
            "border.all",
            ValueType::Token(&XLSB_BORDER_LINE),
            CellSetter::BorderAll,
            true,
        ),
        write_only_entry("border.all.color", COLOR, CellSetter::BorderAllColor, false),
        set(
            "border.left",
            ValueType::Token(&XLSB_BORDER_LINE),
            CellSetter::BorderLeft,
            true,
        ),
        set(
            "border.left.color",
            COLOR,
            CellSetter::BorderLeftColor,
            false,
        ),
        set(
            "border.right",
            ValueType::Token(&XLSB_BORDER_LINE),
            CellSetter::BorderRight,
            true,
        ),
        set(
            "border.right.color",
            COLOR,
            CellSetter::BorderRightColor,
            false,
        ),
        set(
            "border.top",
            ValueType::Token(&XLSB_BORDER_LINE),
            CellSetter::BorderTop,
            true,
        ),
        set("border.top.color", COLOR, CellSetter::BorderTopColor, false),
        set(
            "border.bottom",
            ValueType::Token(&XLSB_BORDER_LINE),
            CellSetter::BorderBottom,
            true,
        ),
        set(
            "border.bottom.color",
            COLOR,
            CellSetter::BorderBottomColor,
            false,
        ),
        constrained(
            "numberformat",
            ValueType::Text,
            CellSetter::NumberFormat,
            Constraint::NotEmpty,
        ),
        set(
            "alignment.horizontal",
            ValueType::Token(&workbook::HORIZONTAL),
            CellSetter::Horizontal,
            false,
        ),
        set(
            "alignment.vertical",
            ValueType::Token(&workbook::VERTICAL),
            CellSetter::Vertical,
            false,
        ),
        set(
            "alignment.wrapText",
            ValueType::Bool,
            CellSetter::WrapText,
            false,
        ),
        constrained(
            "alignment.textRotation",
            ValueType::Int,
            CellSetter::TextRotation,
            Constraint::Int { min: 0, max: 255 },
        ),
        constrained(
            "alignment.indent",
            ValueType::Int,
            CellSetter::Indent,
            Constraint::Int { min: 0, max: 250 },
        ),
        set(
            "alignment.shrinkToFit",
            ValueType::Bool,
            CellSetter::ShrinkToFit,
            false,
        ),
        set(
            "alignment.readingOrder",
            ValueType::Token(&workbook::READING_ORDER),
            CellSetter::ReadingOrder,
            false,
        ),
        set(
            "superscript",
            ValueType::Bool,
            CellSetter::Superscript,
            true,
        ),
        set("subscript", ValueType::Bool, CellSetter::Subscript, true),
        set(
            "protection.locked",
            ValueType::Bool,
            CellSetter::Locked,
            true,
        ),
        set(
            "fillPattern",
            ValueType::Token(&workbook::FILL_PATTERN),
            CellSetter::FillPattern,
            true,
        ),
        set("fillBg", COLOR, CellSetter::FillBg, true),
        set(
            "border.diagonal",
            ValueType::Token(&XLSB_BORDER_LINE),
            CellSetter::Diagonal,
            true,
        ),
        set(
            "border.diagonal.color",
            COLOR,
            CellSetter::DiagonalColor,
            true,
        ),
        set(
            "border.diagonalUp",
            ValueType::Bool,
            CellSetter::DiagonalUp,
            true,
        ),
        set(
            "border.diagonalDown",
            ValueType::Bool,
            CellSetter::DiagonalDown,
            true,
        ),
        set(
            "type",
            ValueType::Token(&crate::format::workbook::cell_type::CELL_TYPE),
            CellSetter::Type,
            false,
        ),
        write_only_entry("runs", ValueType::Text, CellSetter::Runs, false),
    ],
    [
        // `text` names `value`, as in the XLSX cell registry.
        Alias {
            name: "text",
            entry: 0,
        },
        Alias {
            name: "bold",
            entry: 3,
        },
        Alias {
            name: "italic",
            entry: 4,
        },
        Alias {
            name: "font.strike",
            entry: 5,
        },
        Alias {
            name: "strikethrough",
            entry: 5,
        },
        Alias {
            name: "font.underline",
            entry: 6,
        },
        Alias {
            name: "font",
            entry: 7,
        },
        Alias {
            name: "fontname",
            entry: 7,
        },
        Alias {
            name: "size",
            entry: 8,
        },
        Alias {
            name: "fontsize",
            entry: 8,
        },
        Alias {
            name: "color",
            entry: 9,
        },
        Alias {
            name: "bgcolor",
            entry: 10,
        },
        Alias {
            name: "bg",
            entry: 10,
        },
        Alias {
            name: "border",
            entry: 11,
        },
        Alias {
            name: "border.color",
            entry: 12,
        },
        Alias {
            name: "numfmt",
            entry: 21,
        },
        Alias {
            name: "format",
            entry: 21,
        },
        Alias {
            name: "halign",
            entry: 22,
        },
        Alias {
            name: "align",
            entry: 22,
        },
        Alias {
            name: "valign",
            entry: 23,
        },
        Alias {
            name: "wrap",
            entry: 24,
        },
        Alias {
            name: "wraptext",
            entry: 24,
        },
        Alias {
            name: "rotation",
            entry: 25,
        },
        Alias {
            name: "indent",
            entry: 26,
        },
        Alias {
            name: "readingorder",
            entry: 28,
        },
        Alias {
            name: "font.superscript",
            entry: 29,
        },
        Alias {
            name: "font.subscript",
            entry: 30,
        },
        Alias {
            name: "locked",
            entry: 31,
        },
        Alias {
            name: "border.diagonal.style",
            entry: 34,
        },
    ],
);

pub(super) const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    spec
}

pub(crate) const CELL_WRITE_PROPS: &[PropSpec] = &CELL_WRITE_TABLE.readable();

/// How many write properties have no read property of the same name: the
/// write-only payloads (`value`, `clear`, `border.all`, `border.all.color`).
const fn write_only_count() -> usize {
    let mut count = 0;
    let mut write_index = 0;
    while write_index < CELL_WRITE_PROPS.len() {
        let mut found = false;
        let mut index = 0;
        while index < CELL_PROPS.len() {
            if same_name(CELL_PROPS[index].name, CELL_WRITE_PROPS[write_index].name) {
                found = true;
            }
            index += 1;
        }
        if !found {
            count += 1;
        }
        write_index += 1;
    }
    count
}

const WRITE_ONLY_COUNT: usize = write_only_count();

/// Capability projection for cell writes.  The read projection remains the
/// local `CELL_PROPS` slice with matching registry properties upgraded to
/// writable; the write-only entries are appended so the capability report
/// exposes their registry types and set flags. Only add accepts `ref`.
const fn cell_capability_array() -> [PropSpec; CELL_PROPS.len() + WRITE_ONLY_COUNT + 1] {
    let mut props = [PropSpec::new("", ValueType::Text); CELL_PROPS.len() + WRITE_ONLY_COUNT + 1];
    let mut index = 0;
    while index < CELL_PROPS.len() {
        let mut prop = CELL_PROPS[index];
        if same_name(prop.name, "link")
            || same_name(prop.name, "tooltip")
            || same_name(prop.name, "display")
        {
            prop.access.set = true;
            prop.access.add = true;
            prop.admission.clear = true;
        }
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
        if same_name(prop.name, "merge") {
            prop.access.set = true;
            prop.access.add = true;
            prop.admission = MERGE_WRITE_PROPS[0].admission;
        }
        props[index] = prop;
        index += 1;
    }
    let mut next = CELL_PROPS.len();
    let mut write_index = 0;
    while write_index < CELL_WRITE_PROPS.len() {
        let write = CELL_WRITE_PROPS[write_index];
        let mut found = false;
        let mut read = 0;
        while read < CELL_PROPS.len() {
            if same_name(CELL_PROPS[read].name, write.name) {
                found = true;
            }
            read += 1;
        }
        if !found {
            props[next] = write;
            next += 1;
        }
        write_index += 1;
    }
    let mut reference = write_only("ref", ValueType::Text);
    reference.access.add = true;
    props[next] = reference;
    props
}

pub(crate) static CELL_CAPABILITY_PROPS: &[PropSpec] = &cell_capability_array();

/// The properties a range target accepts: the cell setters (applied to
/// every cell of the range) and `merge`.
pub(crate) static RANGE_PROPS: &[PropSpec] = &range_props();

/// The index of `merge` in [`RANGE_PROPS`].
pub(crate) const RANGE_MERGE_INDEX: usize = CELL_WRITE_PROPS.len();

const fn range_props() -> [PropSpec; CELL_WRITE_PROPS.len() + 1] {
    let mut props = [PropSpec::new("", ValueType::Text); CELL_WRITE_PROPS.len() + 1];
    let mut index = 0;
    while index < CELL_WRITE_PROPS.len() {
        // A range reads no per-cell property; its setters are write-only.
        let mut prop = CELL_WRITE_PROPS[index];
        prop.access.get = false;
        prop.access.add = false;
        props[index] = prop;
        index += 1;
    }
    props[CELL_WRITE_PROPS.len()] = MERGE_WRITE_PROPS[0];
    // A range reads whether it is one merge.
    props[CELL_WRITE_PROPS.len()].ty = ValueType::Bool;
    props
}

/// The XLSB merge setter: a boolean or word on a range, or a list of ranges
/// on a cell or worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum MergeSetter {
    Merge,
}

pub(crate) const MERGE_WRITE_TABLE: Table<MergeSetter, 1, 0> = Table::new(
    [Entry {
        spec: PropSpec::new("merge", ValueType::Scalar),
        access: Access::Set(MergeSetter::Merge),
        constraint: Constraint::None,
        clear: true,
    }],
    [],
);

pub(crate) const MERGE_WRITE_PROPS: &[PropSpec] = &MERGE_WRITE_TABLE.readable();

const fn same_name(left: &str, right: &str) -> bool {
    let left = left.as_bytes();
    let right = right.as_bytes();
    if left.len() != right.len() {
        return false;
    }
    let mut index = 0;
    while index < left.len() {
        let mut a = left[index];
        let mut b = right[index];
        if a.is_ascii_uppercase() {
            a = a.to_ascii_lowercase();
        }
        if b.is_ascii_uppercase() {
            b = b.to_ascii_lowercase();
        }
        if a != b {
            return false;
        }
        index += 1;
    }
    true
}

#[path = "../xlsx_print.rs"]
pub(crate) mod print;

pub(super) static DIRECTION: Entry<()> = Entry {
    spec: write_only("direction", ValueType::Token(&settings::DIRECTION)),
    access: Access::Set(()),
    constraint: Constraint::None,
    clear: false,
};

const fn title_entry(name: &'static str, index: usize) -> Entry<usize> {
    Entry {
        spec: write_only(name, ValueType::Text),
        access: Access::Set(index),
        constraint: Constraint::None,
        clear: false,
    }
}

pub(super) static TITLES: Table<usize, 2, 0> = Table::new(
    [
        title_entry("printTitleRows", 0),
        title_entry("printTitleCols", 1),
    ],
    [],
);

/// The sheet password, stored as its 16-bit verifier; empty removes it.
pub(super) static PASSWORD: Entry<usize> = title_entry("password", 0);

const fn sheet_props_with_writes() -> [PropSpec; print::SHEET.len() + super::setup::PROPS.len() + 6]
{
    let mut props =
        [PropSpec::new("", ValueType::Text); print::SHEET.len() + super::setup::PROPS.len() + 6];
    let mut index = 0;
    while index < print::SHEET.len() {
        let mut prop = print::SHEET[index];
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
    let settings = settings::TABLE.readable();
    let mut i = 0;
    while i < settings.len() {
        props[3 + i] = settings[i];
        i += 1;
    }
    let mut j = 0;
    while j < super::setup::PROPS.len() {
        props[index] = super::setup::PROPS[j];
        index += 1;
        j += 1;
    }
    props[index] = DIRECTION.readable();
    let [rows, cols] = TITLES.readable();
    props[index + 1] = rows;
    props[index + 2] = cols;
    props[index + 3] = PASSWORD.readable();
    props[index + 4] = MERGE_WRITE_PROPS[0];
    props[index + 4].access.get = false;
    props[index + 5] = SHEET_WRITE_PROPS[3];
    props
}

/// XLSB's local sheet table with registry-derived setter access.
pub(crate) static SHEET_PROPS: &[PropSpec] = &sheet_props_with_writes();

/// XLSB's node exposes only this subset of the shared workbook cell
/// vocabulary.  Keeping the local key order identical to the filtered table
/// makes `Props::get(index)` safe after unsupported properties are removed.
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
    Underline,
    FontColor,
    FontSize,
    FontName,
    Fill,
    BorderLeft,
    BorderLeftColor,
    BorderRight,
    BorderRightColor,
    BorderTop,
    BorderTopColor,
    BorderBottom,
    BorderBottomColor,
    WrapText,
    Horizontal,
    Vertical,
    TextRotation,
    Indent,
    ShrinkToFit,
    ReadingOrder,
    NumberFormat,
    Merge,
    MergeAnchor,
    Display,
    Superscript,
    Subscript,
    FillPattern,
    FillBg,
    BorderDiagonal,
    BorderDiagonalColor,
    BorderDiagonalUp,
    BorderDiagonalDown,
    Locked,
    FormulaHidden,
    QuotePrefix,
    NumFmtId,
    FontOutline,
    FontShadow,
    FontCondense,
    FontExtend,
    FontCharset,
    FontFamily,
    FontScheme,
    JustifyLastLine,
}

impl CellKey {
    const ALL: &'static [Self] = &[
        Self::Type,
        Self::Formula,
        Self::CachedValue,
        Self::Evaluated,
        Self::ArrayFormula,
        Self::ArrayRef,
        Self::Empty,
        Self::Bold,
        Self::Italic,
        Self::Strike,
        Self::Underline,
        Self::FontColor,
        Self::FontSize,
        Self::FontName,
        Self::Fill,
        Self::BorderLeft,
        Self::BorderLeftColor,
        Self::BorderRight,
        Self::BorderRightColor,
        Self::BorderTop,
        Self::BorderTopColor,
        Self::BorderBottom,
        Self::BorderBottomColor,
        Self::WrapText,
        Self::Horizontal,
        Self::Vertical,
        Self::TextRotation,
        Self::Indent,
        Self::ShrinkToFit,
        Self::ReadingOrder,
        Self::NumberFormat,
        Self::Merge,
        Self::MergeAnchor,
        Self::Display,
        Self::Superscript,
        Self::Subscript,
        Self::FillPattern,
        Self::FillBg,
        Self::BorderDiagonal,
        Self::BorderDiagonalColor,
        Self::BorderDiagonalUp,
        Self::BorderDiagonalDown,
        Self::Locked,
        Self::FormulaHidden,
        Self::QuotePrefix,
        Self::NumFmtId,
        Self::FontOutline,
        Self::FontShadow,
        Self::FontCondense,
        Self::FontExtend,
        Self::FontCharset,
        Self::FontFamily,
        Self::FontScheme,
        Self::JustifyLastLine,
    ];

    pub(crate) fn at(index: usize) -> Option<Self> {
        Self::ALL.get(index).copied()
    }
}

pub(crate) static CELL_PROPS: &[PropSpec] = &[
    workbook::CELL_PROPS[0],
    workbook::CELL_PROPS[1],
    workbook::CELL_PROPS[2],
    workbook::CELL_PROPS[3],
    workbook::CELL_PROPS[4],
    workbook::CELL_PROPS[5],
    workbook::CELL_PROPS[6],
    workbook::CELL_PROPS[7],
    workbook::CELL_PROPS[8],
    workbook::CELL_PROPS[9],
    // The binary font keeps a single underline; advertise what it stores.
    PropSpec::new("underline", ValueType::Token(&XLSB_UNDERLINE)),
    workbook::CELL_PROPS[11],
    workbook::CELL_PROPS[14],
    workbook::CELL_PROPS[15],
    workbook::CELL_PROPS[16],
    workbook::CELL_PROPS[19],
    workbook::CELL_PROPS[20],
    workbook::CELL_PROPS[21],
    workbook::CELL_PROPS[22],
    workbook::CELL_PROPS[23],
    workbook::CELL_PROPS[24],
    workbook::CELL_PROPS[25],
    workbook::CELL_PROPS[26],
    workbook::CELL_PROPS[31],
    workbook::CELL_PROPS[32],
    workbook::CELL_PROPS[33],
    workbook::CELL_PROPS[34],
    workbook::CELL_PROPS[35],
    workbook::CELL_PROPS[36],
    workbook::CELL_PROPS[37],
    workbook::CELL_PROPS[42],
    workbook::CELL_PROPS[43],
    workbook::CELL_PROPS[44],
    PropSpec::new("display", ValueType::Text),
    workbook::CELL_PROPS[12],
    workbook::CELL_PROPS[13],
    workbook::CELL_PROPS[17],
    workbook::CELL_PROPS[18],
    workbook::CELL_PROPS[27],
    workbook::CELL_PROPS[28],
    workbook::CELL_PROPS[29],
    workbook::CELL_PROPS[30],
    workbook::CELL_PROPS[38],
    workbook::CELL_PROPS[39],
    workbook::CELL_PROPS[40],
    workbook::CELL_PROPS[41],
    workbook::CELL_PROPS[45],
    workbook::CELL_PROPS[46],
    workbook::CELL_PROPS[47],
    workbook::CELL_PROPS[48],
    workbook::CELL_PROPS[49],
    workbook::CELL_PROPS[50],
    workbook::CELL_PROPS[51],
    workbook::CELL_PROPS[53],
    crate::format::workbook::links::PROPS[0],
    crate::format::workbook::links::PROPS[1],
    crate::format::workbook::links::PROPS[2],
];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NamedRangeKey {
    Name,
    Ref,
    Scope,
    Comment,
    Hidden,
    Volatile,
}

impl NamedRangeKey {
    const ALL: &'static [Self] = &[
        Self::Name,
        Self::Ref,
        Self::Scope,
        Self::Comment,
        Self::Hidden,
        Self::Volatile,
    ];

    pub(crate) fn at(index: usize) -> Option<Self> {
        Self::ALL.get(index).copied()
    }
}

/// The XLSB defined-name setters: `add` takes `name`, `ref`
/// and an optional `scope` (a sheet name; absent is workbook scope) and
/// `comment`; `set` replaces `ref` and `comment`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NamedRangeSetter {
    Name,
    Ref,
    Scope,
    Comment,
}

pub(crate) const NAMED_RANGE_WRITE_TABLE: Table<NamedRangeSetter, 4, 0> = Table::new(
    [
        Entry {
            spec: PropSpec::new("name", ValueType::Text),
            access: Access::Add(NamedRangeSetter::Name),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("ref", ValueType::Text),
            access: Access::SetAndAdd(NamedRangeSetter::Ref),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("scope", ValueType::Text),
            access: Access::Add(NamedRangeSetter::Scope),
            constraint: Constraint::NotEmpty,
            clear: false,
        },
        Entry {
            spec: PropSpec::new("comment", ValueType::Text),
            access: Access::SetAndAdd(NamedRangeSetter::Comment),
            constraint: Constraint::Chars { max: 255 },
            clear: true,
        },
    ],
    [],
);

const NAMED_RANGE_WRITE_PROPS: &[PropSpec] = &NAMED_RANGE_WRITE_TABLE.readable();

const fn named_range_props() -> [PropSpec; 6] {
    let mut props = [
        workbook::NAMED_RANGE_PROPS[0],
        workbook::NAMED_RANGE_PROPS[1],
        workbook::NAMED_RANGE_PROPS[2],
        workbook::NAMED_RANGE_PROPS[3],
        PropSpec::new("hidden", ValueType::Bool),
        PropSpec::new("volatile", ValueType::Bool),
    ];
    let mut index = 0;
    while index < NAMED_RANGE_WRITE_PROPS.len() {
        props[index].access.set = NAMED_RANGE_WRITE_PROPS[index].access.set;
        props[index].access.add = NAMED_RANGE_WRITE_PROPS[index].access.add;
        props[index].admission = NAMED_RANGE_WRITE_PROPS[index].admission;
        index += 1;
    }
    props
}

pub(crate) static NAMED_RANGE_PROPS: &[PropSpec] = &named_range_props();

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

// The binary leaf already retains these parts, but the XLSB adapter does
// not project them into ordinary nodes yet (the worksheet features are
// projected).  Keep the reasons format-local; in particular, do not
// inherit the XLSX follow-ups from the shared table.
static OLE_GAP: GapSpec = element_gap(
    "ole",
    "not supported yet",
    "XLSB OLE objects are retained by the leaf but are not projected into nodes yet",
);

const fn with_props(
    element: &'static ElementSpec<Kind>,
    props: &'static [PropSpec],
    gap: Option<&'static GapSpec>,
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
        gap,
    }
}

/// A chart axis resolves by its role, like the XLSX axis.
const XLSB_AXIS: ElementSpec<Kind> = ElementSpec {
    props: super::chart::AXIS_PROPS,
    identities: &["role"],
    gap: None,
    paths: &[
        "/<sheet>/chart[N]/axis[@role=<role>]",
        "/<sheet>/chart[N]/axis[N]",
    ],
    ..workbook::SPEC.elements[11]
};

const fn with_gap(
    element: &'static ElementSpec<Kind>,
    gap: Option<&'static GapSpec>,
) -> ElementSpec<Kind> {
    with_props(element, element.props, gap)
}

// `Kind` is shared with the workbook resolver and its discriminants are the
// indices of the common table.  Rebuild the array in that order so the XLSB
// resolver can use the local `SPEC` without duplicating the vocabulary.
static ELEMENTS: [ElementSpec<Kind>; 28] = [
    with_props(&workbook::SPEC.elements[0], WORKBOOK_PROPS, None),
    with_props(&workbook::SPEC.elements[1], SHEET_PROPS, None),
    with_props(&workbook::SPEC.elements[2], CELL_CAPABILITY_PROPS, None),
    with_props(&workbook::SPEC.elements[3], RANGE_PROPS, None),
    with_props(&workbook::SPEC.elements[4], ROW_CAPABILITY_PROPS, None),
    with_props(&workbook::SPEC.elements[5], COLUMN_PROPS, None),
    with_props(
        &workbook::SPEC.elements[6],
        super::feature_write::table::PROPS,
        None,
    ),
    with_props(&workbook::SPEC.elements[7], NAMED_RANGE_PROPS, None),
    with_props(
        &workbook::SPEC.elements[8],
        super::features::COMMENT_PROPS,
        None,
    ),
    with_props(&workbook::SPEC.elements[9], super::chart::CHART_PROPS, None),
    with_props(
        &workbook::SPEC.elements[10],
        super::chart::SERIES_PROPS,
        None,
    ),
    XLSB_AXIS,
    with_props(
        &workbook::SPEC.elements[12],
        crate::format::workbook::objects::PIVOT,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[13],
        crate::format::workbook::objects::SLICER,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[14],
        crate::format::workbook::objects::sparkline::PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[15],
        super::features::VALIDATION_PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[16],
        super::features::CF_PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[17],
        super::features::AUTOFILTER_PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[18],
        super::features::HYPERLINK_PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[19],
        crate::format::workbook::objects::MERGE,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[20],
        super::features::PICTURE_PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[21],
        super::features::SHAPE_PROPS,
        None,
    ),
    with_gap(&workbook::SPEC.elements[22], Some(&OLE_GAP)),
    with_props(
        &workbook::SPEC.elements[23],
        super::features::ROW_BREAK_PROPS,
        None,
    ),
    with_props(
        &workbook::SPEC.elements[24],
        super::features::COL_BREAK_PROPS,
        None,
    ),
    with_props(&workbook::SPEC.elements[25], super::runs::PROPS, None),
    ElementSpec {
        ..workbook::SPEC.elements[26]
    },
    ElementSpec {
        ..workbook::SPEC.elements[27]
    },
];

// These are the workbook properties whose shared baseline deliberately does
// not claim a read.  The values are the same gaps as XLSX's table, but the
// reasons describe the XLSB leaf and its deferred binary parts.
static GAPS: &[GapSpec] = &[
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "namedrange",
            context: "opaque-name-reference",
        },
        code: Code::UnsupportedCapability,
        follow_up: "XLSB name indices in additional formula carriers",
        reason: "Removing a name can change indexes used by unreadable formulas, so update those formulas in Excel first.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "sheet",
            context: "print-area-opaque-name-reference",
        },
        code: Code::UnsupportedProperty,
        follow_up: "XLSB name indices in additional formula carriers",
        reason: "Clearing the print area can change name indexes used by unreadable formulas, so clear it in Excel.",
    },
    property_gap(
        "cell",
        "computedValue",
        "follow-up: project computed values in cell views",
        "node views do not evaluate; `File::evaluate` and `File::recalculate` compute formula results from the full grid; the source cached-value fallback has no formula text",
    ),
    property_gap(
        "cell",
        "alignment.relativeIndent",
        "not supported yet",
        "the XLSB node does not project this alignment attribute into cell properties",
    ),
    property_gap(
        "cell",
        "phonetic",
        "not supported yet",
        "XLSB phonetic runs are retained by the leaf but not projected into cell properties yet",
    ),
    property_gap(
        "cell",
        "alt",
        "not supported yet",
        "XLSB in-cell pictures are not read by the unified adapter",
    ),
];

/// XLSB capability table: shared workbook structure, with binary-leaf gap
/// metadata and property follow-ups.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: workbook::SPEC.root,
    elements: &ELEMENTS,
    gaps: GAPS,
};

check_format_spec!(SPEC);
