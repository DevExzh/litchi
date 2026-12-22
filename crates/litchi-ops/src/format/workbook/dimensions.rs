//! Excel row and column setters. Both formats read `outlineLevel` and accept
//! `outline`, `outlineLevel` and `group` for the same field.

use super::spec::{COLUMN_PROPS, ROW_PROPS};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::Length;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Setter {
    Size,
    Hidden,
    Outline,
    Collapsed,
}

type Dimensions = Table<Setter, 4, 2>;

const fn table(size: PropSpec, constraint: Constraint) -> Dimensions {
    const fn set(spec: PropSpec, setter: Setter, constraint: Constraint) -> Entry<Setter> {
        Entry {
            spec,
            access: Access::Set(setter),
            constraint,
            clear: true,
        }
    }
    let mut outline = PropSpec::new("outline", ROW_PROPS[2].ty);
    outline.access.get = false;
    Table::new(
        [
            set(size, Setter::Size, constraint),
            set(ROW_PROPS[1], Setter::Hidden, Constraint::None),
            set(outline, Setter::Outline, Constraint::Int { min: 0, max: 7 }),
            set(ROW_PROPS[3], Setter::Collapsed, Constraint::None),
        ],
        [
            Alias {
                name: "group",
                entry: 2,
            },
            Alias {
                name: "outlinelevel",
                entry: 2,
            },
        ],
    )
}

pub(crate) static COLUMN_WRITE_TABLE: Dimensions = table(
    COLUMN_PROPS[0],
    Constraint::Number {
        min: 0.0,
        max: 255.0,
    },
);

pub(crate) const fn rows(max: Length) -> Dimensions {
    table(
        ROW_PROPS[0],
        Constraint::Length {
            min: Length::ZERO,
            max,
        },
    )
}

pub(crate) const fn row_props(table: &Dimensions) -> [PropSpec; 6] {
    let [height, hidden, outline, collapsed] = table.readable();
    [
        height,
        hidden,
        level(outline),
        collapsed,
        ROW_PROPS[4],
        outline,
    ]
}

const fn level(mut prop: PropSpec) -> PropSpec {
    prop.name = "outlineLevel";
    prop.access.get = true;
    prop
}

pub(crate) static COLUMN_CAPABILITY_PROPS: &[PropSpec] = &{
    let [width, hidden, outline, collapsed] = COLUMN_WRITE_TABLE.readable();
    [
        width,
        hidden,
        COLUMN_PROPS[2],
        level(outline),
        collapsed,
        outline,
    ]
};
