//! Index the shared shape descriptors without duplicating their metadata.
//! Only the original assignment keys participate in write lookup. The
//! inherited fields and frame capabilities do not change that domain.

use super::{
    SHAPE_ALIAS_COUNT, SHAPE_FIELDS, SHAPE_WRITE_ALIASES, SHAPE_WRITE_COUNT, ShapeSetter,
    shape_write_entries,
};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Entry, PropertyIndex, Table};

pub(in crate::format::pptx) struct ShapeIndex {
    index: PropertyIndex<SHAPE_WRITE_COUNT, SHAPE_ALIAS_COUNT>,
    access: [Access<ShapeSetter>; SHAPE_WRITE_COUNT],
}

pub(in crate::format::pptx) static SHAPE_WRITE_TABLE: ShapeIndex = {
    let entries = shape_write_entries();
    let mut access = [Access::ReadOnly; SHAPE_WRITE_COUNT];
    let mut i = 0;
    while i < entries.len() {
        access[i] = entries[i].access;
        i += 1;
    }
    ShapeIndex {
        index: Table::new(entries, SHAPE_WRITE_ALIASES).index,
        access,
    }
};

fn field(i: usize) -> PropSpec {
    // The write-only text assignment follows the inherited fields.
    SHAPE_FIELDS[if i == SHAPE_WRITE_COUNT - 1 {
        SHAPE_FIELDS.len() - 1
    } else {
        i
    }]
}

impl ShapeIndex {
    fn entry(&self, i: usize) -> Entry<ShapeSetter> {
        let spec = field(i);
        match self.access[i] {
            Access::ReadOnly => Entry::read(spec),
            access => Entry {
                spec,
                access,
                constraint: spec.admission.constraint,
                clear: spec.admission.clear,
            },
        }
    }

    pub(in crate::format::pptx) fn lookup(&self, key: &str) -> Option<(usize, Entry<ShapeSetter>)> {
        let i = self.index.lookup(key, &|i| field(i).name)?;
        Some((i, self.entry(i)))
    }

    pub(in crate::format::pptx) fn resolve(
        &self,
        key: &str,
    ) -> crate::Result<(usize, Entry<ShapeSetter>)> {
        let i = self.index.resolve(key, &|i| field(i).name)?;
        Ok((i, self.entry(i)))
    }
}

#[test]
fn inherited_suffix_preserves_each_assignment_and_alias() {
    for (i, original) in shape_write_entries().iter().enumerate() {
        let (at, entry) = SHAPE_WRITE_TABLE.resolve(original.spec.name).unwrap();
        assert_eq!(at, i);
        assert_eq!(
            entry.readable(),
            original.readable(),
            "{}",
            original.spec.name
        );
    }
    for alias in SHAPE_WRITE_ALIASES {
        assert_eq!(
            SHAPE_WRITE_TABLE.resolve(alias.name).unwrap().0,
            alias.entry
        );
    }
}
