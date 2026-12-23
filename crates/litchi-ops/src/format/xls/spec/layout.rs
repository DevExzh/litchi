//! Row and column setters and the keys they expose to XLS clients.

use super::write_only;
use crate::format::workbook::dimensions;
use crate::node::spec::PropSpec;
use crate::registry::{Access, Constraint, Entry, Table};
use crate::value::ValueType;
pub(crate) use dimensions::{COLUMN_WRITE_TABLE, Setter as LayoutSetter};
pub(crate) static ROW_WRITE_TABLE: Table<LayoutSetter, 4, 2> =
    dimensions::rows(crate::value::Length::from_points(409));

// BIFF8 supports clearing outline markers but requires explicit
// assignments for sizes and visibility.
const fn layout_props(shared: &[PropSpec]) -> [PropSpec; 6] {
    let mut size = shared[0];
    size.admission = crate::registry::Admission::NONE;
    let mut hidden = shared[1];
    hidden.admission.clear = false;
    [size, hidden, shared[2], shared[3], shared[4], shared[5]]
}

pub(super) static ROW_CAPABILITY_PROPS: [PropSpec; 6] =
    layout_props(&dimensions::row_props(&ROW_WRITE_TABLE));
pub(in crate::format::xls) static AUTOFIT: Entry<()> = Entry {
    spec: write_only("autofit", ValueType::Bool),
    access: Access::Set(()),
    constraint: Constraint::None,
    clear: false,
};
pub(super) static COLUMN_CAPABILITY_PROPS: [PropSpec; 7] = {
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
    ]
};
