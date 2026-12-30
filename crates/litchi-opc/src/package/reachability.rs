//! Part ownership after a relationship or an entire owner is removed.

use super::{BrokenTarget, OpcPackage};
use crate::{OpcError, PackURI, Result};
use std::collections::HashSet;

impl OpcPackage {
    /// Stored part names reachable by internal links from the package root.
    /// Uses only relationship metadata, including on lazy packages.
    ///
    /// # Errors
    /// Returns a malformed or missing target under [`BrokenTarget::Report`].
    pub fn reachable_parts(&self, broken: BrokenTarget) -> Result<HashSet<PackURI>> {
        let mut seen = HashSet::with_capacity(self.part_count());
        let mut pending = vec![self.rels()];
        while let Some(links) = pending.pop() {
            for link in links.iter().filter(|link| !link.is_external()) {
                let target = match link.target_partname() {
                    Ok(target) => target,
                    Err(_) if broken == BrokenTarget::Skip => continue,
                    Err(error) => return Err(error),
                };
                let Some(part) = self.part_metadata(&target) else {
                    if broken == BrokenTarget::Report {
                        return Err(OpcError::PartNotFound(target.to_string()));
                    }
                    continue;
                };
                if seen.insert(part.partname().clone()) && !part.rels().is_empty() {
                    pending.push(part.rels());
                }
            }
        }
        Ok(seen)
    }

    /// Discard only parts that lost their last path from the root since
    /// [`Self::reachable_parts`] captured `before`. Returns the remaining live
    /// set and the sorted names of parts discarded by this call. Members
    /// already removed by the caller are absent from both collections.
    ///
    /// # Errors
    /// Reports broken internal links under [`BrokenTarget::Report`] before
    /// discarding any parts.
    pub fn remove_detached_parts(
        &mut self,
        before: HashSet<PackURI>,
        broken: BrokenTarget,
    ) -> Result<(HashSet<PackURI>, Vec<PackURI>)> {
        let live = self.reachable_parts(broken)?;
        let mut removed = Vec::new();
        for part in self.iter_parts() {
            let name = part.partname();
            if before.contains(name) && !live.contains(name) {
                removed.push(name.clone());
            }
        }
        removed.sort_unstable_by(|a, b| a.as_str().cmp(b.as_str()));
        for name in &removed {
            self.remove_part(name);
        }
        Ok((live, removed))
    }
}
