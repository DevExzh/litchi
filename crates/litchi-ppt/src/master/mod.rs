//! Typed inventory and transactional snapshots for legacy PPT masters.
//!
//! Main and title masters are listed by `MasterPersistAtom` records, while
//! notes and handout masters are named by `DocumentAtom`.  This owner accepts
//! the existing parsed [`Record`](crate::records::Record) tree and an explicit persist
//! catalog, so it stays independent of a particular `Presentation` parser.

mod codec;
pub(crate) mod locate;
pub mod metadata;
mod model;
mod validation;

#[cfg(test)]
mod tests;

pub use codec::{parse, parse_presentation};
pub use model::{
    Handout, Identity, Inventory, Kind, Main, Master, Notes, Object, Objects, Persist, RecordRef,
    Scope, Title, Unknown,
};

use crate::package::Result;
use crate::presentation::Presentation;

impl Presentation {
    /// Enumerate the masters referenced by the live `DocumentContainer`.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn masters(&self) -> Result<Inventory<'_>> {
        self.check_source()?;
        let records = self.inner.parser.try_find_records_ref()?;
        // The tree and its traversal order are immutable. Save positions,
        // never borrowed records, and leave failed lookups retryable.
        let persisted = self.inner.master_records.get_or_try_init(|| -> Result<_> {
            let mut persisted = Vec::new();
            for (&persist_id, &offset) in self.inner.persist_mapping.iter() {
                if persist_id == 0 {
                    continue;
                }
                let persist_offset = usize::try_from(offset).map_err(|_err| {
                    crate::package::Error::Corrupted("persist offset exceeds usize".into())
                })?;
                // An admitted top-level record already has exactly the payload
                // and children a fresh parse here would produce. Keep the first
                // equal record in traversal order, including for duplicate masters.
                let resolved = self.inner.parser.record_at(
                    self.document_stream(),
                    persist_offset,
                    &self.inner.source_limits,
                )?;
                if let Some(record) = records.iter().position(|&candidate| {
                    std::ptr::eq(candidate, resolved.as_ref()) || candidate == resolved.as_ref()
                }) {
                    persisted.try_reserve(1).map_err(|_err| {
                        crate::package::Error::AllocationFailed("PPT master index")
                    })?;
                    persisted.push((persist_id, record));
                }
            }
            persisted.sort_unstable_by_key(|&(id, _)| id);
            Ok(persisted)
        })?;
        let objects = Objects::from_index(persisted, &records);
        parse_presentation(self, &objects)
    }
}
