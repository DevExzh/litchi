//! Row and column setters and the keys they expose to XLS clients.

use super::write_only;
use crate::format::workbook::dimensions;
use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::ValueType;
pub(crate) use dimensions::{COLUMN_WRITE_TABLE, Setter as LayoutSetter};
pub(crate) static ROW_WRITE_TABLE: Table<LayoutSetter, 4, 2> =
    dimensions::rows(crate::value::Length::from_points(409));

// BIFF8 supports clearing outline markers but requires explicit
// assignments for sizes and visibility.
const fn layout_props(shared: &[PropSpec]) -> [PropSpec; 6] {
    let mut size = shared[0];
    size.access.add = true;
    size.admission = crate::registry::Admission::NONE;
    let mut hidden = shared[1];
    hidden.access.add = true;
    hidden.admission.clear = false;
    [size, hidden, shared[2], shared[3], shared[4], shared[5]]
}

pub(in crate::format::xls) static COLS: Entry<()> = Entry {
    spec: write_only("cols", ValueType::Int),
    constraint: Constraint::Int { min: 0, max: 256 },
    access: Access::Add(()),
    clear: false,
};
pub(super) static ROW_CAPABILITY_PROPS: [PropSpec; 7] = {
    let [height, hidden, level, collapsed, custom, outline] =
        layout_props(&dimensions::row_props(&ROW_WRITE_TABLE));
    [
        height,
        hidden,
        level,
        collapsed,
        custom,
        outline,
        COLS.readable(),
    ]
};
pub(in crate::format::xls) static AUTOFIT: Entry<()> = Entry {
    spec: write_only("autofit", ValueType::Bool),
    access: Access::Set(()),
    constraint: Constraint::None,
    clear: false,
};
pub(in crate::format::xls) static COLUMN_FORMAT: Table<(), 1, 2> = Table::new(
    [Entry {
        spec: PropSpec::new("numberformat", ValueType::Text),
        access: Access::Set(()),
        constraint: Constraint::NotEmpty,
        clear: false,
    }],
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
pub(crate) static COLUMN_ALIASES: &[crate::registry::PropAlias] = &{
    let [group, outline] = COLUMN_WRITE_TABLE.prop_aliases();
    let [numfmt, format] = COLUMN_FORMAT.prop_aliases();
    [group, outline, numfmt, format]
};
pub(crate) static COLUMN_PROPS: &[PropSpec] = &{
    let p = super::workbook::COLUMN_PROPS;
    [p[0], p[1], p[2], p[3], p[4], COLUMN_FORMAT.readable()[0]]
};
pub(super) static COLUMN_CAPABILITY_PROPS: [PropSpec; 9] = {
    let mut name = write_only("name", ValueType::Text);
    name.access.add = true;
    let [width, hidden, custom, level, collapsed, outline] =
        layout_props(dimensions::COLUMN_CAPABILITY_PROPS);
    [
        width,
        hidden,
        custom,
        level,
        collapsed,
        outline,
        AUTOFIT.readable(),
        COLUMN_FORMAT.readable()[0],
        name,
    ]
};
