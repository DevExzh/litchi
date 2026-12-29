//! Table frame and grid properties.
use super::{
    BORDERS, Kind, LengthSpec, PropSpec, ShapeSetter, TABLE_PROPS, ValueType, borders, length,
    set_only, shape_write_entries,
};

const TABLE_WRITE_COUNT: usize = TABLE_PROPS.len() + BORDERS.len() + 2;
pub(in crate::format::ppt) static TABLE_FRAME: crate::registry::Table<
    ShapeSetter,
    TABLE_WRITE_COUNT,
    0,
> = {
    let mut entries = shape_write_entries::<TABLE_WRITE_COUNT>(TABLE_PROPS, Kind::Table);
    borders(&mut entries, TABLE_PROPS.len(), BORDERS.len());
    entries[TABLE_WRITE_COUNT - 2] = set_only(
        PropSpec::new("colWidths", ValueType::Text),
        ShapeSetter::Drawing,
    );
    entries[TABLE_WRITE_COUNT - 1] = set_only(
        length("rowHeight", LengthSpec::EXTENT),
        ShapeSetter::Drawing,
    );
    crate::registry::Table::new(entries, [])
};
