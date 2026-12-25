//! Write-only references and site selectors augment the readable frame.
use super::{CONNECTOR_PROPS, Kind, PropSpec, ShapeSetter, Tokens, ValueType, shape_write_entries};
use crate::registry::{Access, Alias, Constraint, Entry, Table};

static SIDES: Tokens = Tokens::new(
    "connection side",
    &["top", "left", "bottom", "right", "center"],
    &[],
);
const N: usize = CONNECTOR_PROPS.len();

pub(in crate::format::ppt) static CONNECTOR_FRAME: Table<ShapeSetter, { N + 6 }, 6> = {
    let mut entries = shape_write_entries(CONNECTOR_PROPS, Kind::Connector);
    let names = ["from", "to", "fromIdx", "toIdx", "fromSide", "toSide"];
    let mut i = 0;
    while i < names.len() {
        let ty = match i {
            0 | 1 => ValueType::Text,
            2 | 3 => ValueType::Int,
            _ => ValueType::Token(&SIDES),
        };
        let mut spec = PropSpec::new(names[i], ty);
        spec.access.get = false;
        entries[N + i] = Entry {
            spec,
            access: Access::SetAndAdd(ShapeSetter::Drawing),
            constraint: if i == 2 || i == 3 {
                Constraint::Int {
                    min: 0,
                    max: u32::MAX as i64,
                }
            } else {
                Constraint::None
            },
            clear: i < 2,
        };
        i += 1;
    }
    Table::new(
        entries,
        [
            Alias {
                name: "startSide",
                entry: N + 4,
            },
            Alias {
                name: "endSide",
                entry: N + 5,
            },
            Alias {
                name: "line.width",
                entry: 16,
            },
            Alias {
                name: "line.join",
                entry: 18,
            },
            Alias {
                name: "miter.limit",
                entry: 21,
            },
            Alias {
                name: "line.miterlimit",
                entry: 21,
            },
        ],
    )
};
