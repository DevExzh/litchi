//! Shared table style setters and OfficeCLI names.

use crate::error::{Code, Error, Result};
use crate::format::workbook::spec;
use crate::node::spec::PropSpec;
use crate::props::Props;
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
use crate::value::{Scalar, ValueType};

#[derive(Clone, Copy)]
enum Key {
    Ref,
    Header,
    Total,
    Style,
    Rows,
    Columns,
    First,
    Last,
}
const fn set(n: usize, key: Key) -> Entry<Key> {
    Entry {
        spec: spec::TABLE_PROPS[n],
        access: Access::Set(key),
        clear: n == 3,
        constraint: Constraint::None,
    }
}
const TABLE: Table<Key, 8, 4> = Table::new(
    [
        set(3, Key::Style),
        set(4, Key::Rows),
        set(5, Key::Columns),
        set(6, Key::First),
        set(7, Key::Last),
        set(2, Key::Ref),
        set(8, Key::Header),
        set(9, Key::Total),
    ],
    [
        Alias {
            name: "showcolumnstripes",
            entry: 2,
        },
        Alias {
            name: "showfirstcolumn",
            entry: 3,
        },
        Alias {
            name: "showlastcolumn",
            entry: 4,
        },
        Alias {
            name: "showrowstripes",
            entry: 1,
        },
    ],
);
pub(crate) static PROPS: &[PropSpec; 11] = &capabilities();
const fn capabilities() -> [PropSpec; 11] {
    let mut p = [PropSpec::new("", ValueType::Text); 11];
    let mut i = 0;
    while i < p.len() {
        p[i] = spec::TABLE_PROPS[i];
        i += 1;
    }
    let q = TABLE.readable();
    let mut j = 0;
    while j < q.len() {
        p[[3, 4, 5, 6, 7, 2, 8, 9][j]] = q[j];
        j += 1;
    }
    p
}

#[derive(Default)]
pub(crate) struct Change {
    pub(crate) reference: Option<litchi_sheet::Rect>,
    pub(crate) header: Option<bool>,
    pub(crate) total: Option<bool>,
    pub(crate) name: Option<Option<String>>,
    pub(crate) rows: Option<bool>,
    pub(crate) columns: Option<bool>,
    pub(crate) first: Option<bool>,
    pub(crate) last: Option<bool>,
}
impl Change {
    pub(crate) fn read(props: &Props<'_>) -> Result<Self> {
        let mut c = Self::default();
        let mut seen = [false; 8];
        for (k, v) in props.iter() {
            let (i, entry) = TABLE.resolve(k.as_str())?;
            if std::mem::replace(&mut seen[i], true) {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a table property was assigned twice",
                )
                .with_property_wire(entry.spec.name));
            }
            entry.prepare(Operation::Set, v, |key, value| {
                if matches!(key, Key::Ref) {
                    let Some(Scalar::Text(text)) = value else {
                        return Err(Error::new(Code::InvalidValue, "expected a table range"));
                    };
                    c.reference = Some(
                        litchi_sheet::Rect::from_a1(text)
                            .map_err(|_| Error::new(Code::InvalidValue, "invalid table range"))?,
                    );
                } else if matches!(key, Key::Style) {
                    c.name = Some(match value {
                        Some(Scalar::Text(s)) => Some(s.to_owned()),
                        None => None,
                        _ => {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "expected a table style name",
                            ));
                        },
                    });
                } else {
                    let Some(Scalar::Bool(b)) = value else {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "expected a table style flag",
                        ));
                    };
                    match key {
                        Key::Rows => c.rows = Some(b),
                        Key::Columns => c.columns = Some(b),
                        Key::First => c.first = Some(b),
                        Key::Last => c.last = Some(b),
                        Key::Header => c.header = Some(b),
                        Key::Total => c.total = Some(b),
                        Key::Style | Key::Ref => {},
                    }
                }
                Ok(())
            })?;
        }
        Ok(c)
    }
}
