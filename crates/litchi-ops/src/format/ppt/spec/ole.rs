//! OLE frame metadata and write-only file inputs.
use super::{
    Kind, OLE_PROPS, PropSpec, ShapeSetter, ValueType, same_name, set_only, shape_write_entries,
};
use crate::registry::{Access, Alias, Constraint, Table};

const COUNT: usize = OLE_PROPS.len() + 2;
pub(in crate::format::ppt) static OLE_FRAME: Table<ShapeSetter, COUNT, 1> = {
    let mut entries = shape_write_entries::<COUNT>(OLE_PROPS, Kind::Ole);
    let mut i = 0;
    while i < COUNT {
        if i >= OLE_PROPS.len() {
            let name = if i == OLE_PROPS.len() {
                "src"
            } else {
                "preview"
            };
            entries[i] = set_only(PropSpec::new(name, ValueType::Text), ShapeSetter::Source);
            entries[i].constraint = Constraint::NotEmpty;
        } else if same_name(entries[i].spec.name, "progId") {
            entries[i].access = Access::Set(ShapeSetter::Source);
            entries[i].constraint = Constraint::NotEmpty;
        }
        if let Access::Set(setter) = entries[i].access
            && !matches!(setter, ShapeSetter::Order)
        {
            entries[i].access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    Table::new(entries, [Alias::of(&entries, "path", "src")])
};
