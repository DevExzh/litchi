//! Slides, layouts, masters and tables share descriptors between navigation,
//! schema export and the writer. Keep only the setter beside each descriptor.
use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Entry, PropertyIndex, Table};

pub(super) struct Properties<S, const N: usize, const A: usize> {
    pub(super) props: [PropSpec; N],
    access: [Access<S>; N],
    index: PropertyIndex<N, A>,
}

impl<S: Copy + 'static, const N: usize, const A: usize> Properties<S, N, A> {
    pub(super) const fn new(entries: [Entry<S>; N], aliases: [Alias; A]) -> Self {
        let mut access = [Access::ReadOnly; N];
        let mut i = 0;
        while i < N {
            access[i] = entries[i].access;
            i += 1;
        }
        let table = Table::new(entries, aliases);
        Self {
            props: table.readable(),
            access,
            index: table.index,
        }
    }

    pub(super) fn name(&self, key: &str) -> Option<&'static str> {
        let i = self.index.lookup(key, &|i| self.props[i].name)?;
        Some(self.props[i].name)
    }

    pub(super) fn resolve(&self, key: &str) -> crate::Result<(usize, Entry<S>)> {
        let i = self.index.resolve(key, &|i| self.props[i].name)?;
        let spec = self.props[i];
        Ok((
            i,
            Entry {
                spec,
                access: self.access[i],
                constraint: spec.admission.constraint,
                clear: spec.admission.clear,
            },
        ))
    }
}
