//! Creation and frame edits share a table registry.
use super::{
    BORDERS, Kind, LengthSpec, PropSpec, ShapeSetter, TABLE_PROPS, ValueType, borders, length,
    same_name, set_only, shape_write_entries,
};

const TABLE_WRITE_COUNT: usize = TABLE_PROPS.len() + BORDERS.len() + 4;
pub(in crate::format::ppt) static TABLE_FRAME: crate::registry::Table<
    ShapeSetter,
    TABLE_WRITE_COUNT,
    1,
> = {
    use crate::registry::{Access, Alias, Constraint};
    let mut entries = shape_write_entries::<TABLE_WRITE_COUNT>(TABLE_PROPS, Kind::Table);
    borders(&mut entries, TABLE_PROPS.len(), BORDERS.len());
    entries[TABLE_WRITE_COUNT - 4] = set_only(
        PropSpec::new("colWidths", ValueType::Text),
        ShapeSetter::Drawing,
    );
    entries[TABLE_WRITE_COUNT - 3] = set_only(
        length("rowHeight", LengthSpec::EXTENT),
        ShapeSetter::Drawing,
    );
    let mut columns = 0;
    let mut i = 0;
    while i < TABLE_WRITE_COUNT - 2 {
        let name = entries[i].spec.name;
        if same_name(name, "rows") || same_name(name, "columns") {
            if same_name(name, "columns") {
                columns = i;
            }
            entries[i].access = Access::Add(ShapeSetter::Drawing);
            entries[i].constraint = Constraint::Int {
                min: 1,
                max: litchi_ppt::writer::MAX_TABLE_DIMENSION as i64,
            };
        } else if let Access::Set(setter) = entries[i].access
            && (matches!(
                setter,
                ShapeSetter::X | ShapeSetter::Y | ShapeSetter::Width | ShapeSetter::Height
            ) || i >= TABLE_WRITE_COUNT - 4)
        {
            entries[i].access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    while i < TABLE_WRITE_COUNT {
        let name = if i == TABLE_WRITE_COUNT - 2 {
            "rowHeights"
        } else {
            "data"
        };
        entries[i] = set_only(PropSpec::new(name, ValueType::Text), ShapeSetter::Drawing);
        entries[i].access = Access::Add(ShapeSetter::Drawing);
        i += 1;
    }
    crate::registry::Table::new(
        entries,
        [Alias {
            name: "cols",
            entry: columns,
        }],
    )
};
