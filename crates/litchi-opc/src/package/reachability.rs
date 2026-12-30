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
        mut before: HashSet<PackURI>,
        broken: BrokenTarget,
    ) -> Result<(HashSet<PackURI>, Vec<PackURI>)> {
        let live = self.reachable_parts(broken)?;
        // An owner that was already unlinked stays byte-for-byte intact.
        // Protect its dependencies without treating it as a live part when
        // the caller checks references in the remaining document.
        let mut pending = Vec::new();
        for part in self.iter_parts() {
            if !part.rels().is_empty()
                && !live.contains(part.partname())
                && !before.contains(part.partname())
            {
                pending.push(part.rels());
            }
        }
        while let Some(links) = pending.pop() {
            for link in links.iter().filter(|link| !link.is_external()) {
                if let Ok(name) = link.target_partname()
                    && let Some(part) = self.part_metadata(&name)
                    && !live.contains(part.partname())
                    && before.remove(part.partname())
                {
                    pending.push(part.rels());
                }
            }
        }
        let mut removed = Vec::new();
        for part in self.iter_parts() {
            let name = part.partname();
            if before.contains(name) && !live.contains(name) {
                removed.push(name.clone());
            }
        }
        removed.sort_unstable_by(|a, b| a.as_str().cmp(b.as_str()));
        self.remove_parts(&removed);
        Ok((live, removed))
    }

    /// Remove a group of parts and return the number present. The caller
    /// updates any relationships that target them.
    pub fn remove_parts(&mut self, names: &[PackURI]) -> usize {
        // Only the original graph needs the signature check. Discarding
        // parts cannot introduce new signature infrastructure.
        if !names.is_empty() {
            self.revoke_exact_source();
        }
        let mut count = 0;
        for name in names {
            count += usize::from(self.discard_part(name));
        }
        count
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::BlobPart;

    #[test]
    fn a_detached_group_revokes_the_source_once_regardless_of_size() {
        for count in [0, 1, 64] {
            let mut package = OpcPackage::new();
            let mut before = HashSet::new();
            for i in 0..count {
                let name = PackURI::new(format!("/xl/media/{i}.png")).unwrap();
                before.insert(name.clone());
                package.add_part(Box::new(BlobPart::new(name, "image/png".into(), vec![1])));
            }
            // Every source revocation asks whether the package is signed.
            let start = package.package_revision();
            let (_, removed) = package
                .remove_detached_parts(before, BrokenTarget::Report)
                .unwrap();
            assert_eq!(removed.len(), count);
            assert_eq!(package.package_revision() - start, u64::from(count != 0));
        }
    }
}
