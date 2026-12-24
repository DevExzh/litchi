//! Worksheet feature registry declarations.
use crate::node::spec::{Access as Flags, PropSpec};
use crate::registry::{Access, Alias, Constraint, Entry};
use crate::value::{ColorContext, LengthSpec, ValueType};

pub(crate) const fn read(name: &'static str, ty: ValueType) -> PropSpec {
    PropSpec::new(name, ty)
}

pub(crate) const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access = Flags {
        get: false,
        set: false,
        add: false,
    };
    spec
}

pub(crate) const fn entry<S: Copy>(spec: PropSpec, access: Access<S>) -> Entry<S> {
    Entry {
        spec,
        access,
        constraint: Constraint::None,
        clear: false,
    }
}

pub(crate) const fn clearable<S: Copy>(spec: PropSpec, access: Access<S>) -> Entry<S> {
    Entry {
        spec,
        access,
        constraint: Constraint::None,
        clear: true,
    }
}

pub(crate) const fn alias(name: &'static str, entry: usize) -> Alias {
    Alias { name, entry }
}

pub(crate) const TEXT: ValueType = ValueType::Text;
pub(crate) const BOOL: ValueType = ValueType::Bool;
pub(crate) const INT: ValueType = ValueType::Int;
pub(crate) const NUMBER: ValueType = ValueType::Number;
pub(crate) const SCALAR: ValueType = ValueType::Scalar;
pub(crate) const SHEET_COLOR: ValueType = ValueType::Color(ColorContext::Spreadsheet);
pub(crate) const DRAWING_COLOR: ValueType = ValueType::Color(ColorContext::Drawing);
pub(crate) const FONT_SIZE: ValueType = ValueType::Length(LengthSpec::FONT_SIZE);

macro_rules! keyed {
    (static $key:ident, $($fields:tt)*) => { keyed!(@table static $key, $($fields)*); };
    ($key:ident, $($fields:tt)*) => { keyed!(@table const $key, $($fields)*); };
    (@table $storage:ident $key:ident, $setter:ty, $table:ident, $props:ident, $keys:ident, [$($entry:expr => $variant:ident),+ $(,)?], [$($alias:expr),* $(,)?]) => {
        pub(crate) $storage $table: Table<
            $setter,
            { <[&str]>::len(&[$(stringify!($variant)),+]) },
            { <[&str]>::len(&[$(stringify!($alias)),*]) },
        > =
            Table::new([$($entry),+], [$($alias),*]);
        pub(crate) $storage $props: &[PropSpec] = &$table.readable();
        pub(crate) $storage $keys: &[$key] = &[$($key::$variant),+];
    };
}

pub(crate) use keyed;
