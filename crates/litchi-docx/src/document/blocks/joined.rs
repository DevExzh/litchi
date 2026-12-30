//! One block list over several containers of a part.
use super::{
    BlockIndex, BlockKind, Blocks, ContainerRoot, NamespaceBindings, index, range_bytes, scan,
};
use crate::error::{Error, Result};
use crate::parts::memo::RawPositions;
use std::sync::Arc;

impl Blocks {
    /// The blocks of several containers of one part, `ranges`, as one list.
    /// Ordinals and direct positions count on from one container to the next.
    pub(crate) fn index_all<'a>(
        part: &Arc<Vec<u8>>,
        ranges: impl IntoIterator<Item = (u32, u32, &'a NamespaceBindings)>,
        root: ContainerRoot,
    ) -> Result<Self> {
        let mut entries = Vec::new();
        let mut kinds = [0u32; BlockKind::COUNT];
        let mut elements = [0u32; BlockKind::COUNT];
        for (start, length, namespaces) in ranges {
            let origin = usize::try_from(start)
                .map_err(|_| Error::InvalidFormat("block container offset overflow".into()))?;
            let fragment = range_bytes(part, start, length);
            let found = index(fragment, origin, namespaces, root, RawPositions::Unproven)?;
            for mut entry in found.entries.into_vec() {
                let kind = &mut kinds[entry.kind.slot()];
                entry.ordinal = *kind;
                *kind += 1;
                if entry.wrapped {
                    entry.direct = scan::NO_DIRECT_POSITION;
                } else if entry.direct != scan::NO_DIRECT_POSITION {
                    let element = &mut elements[entry.element.default_kind().slot()];
                    entry.direct = *element;
                    *element += 1;
                }
                entries.push(entry);
            }
        }
        let index = BlockIndex::from_entries(entries, kinds, RawPositions::Unproven)?;
        Ok(Self::new(Arc::clone(part), Arc::new(index)))
    }
}
