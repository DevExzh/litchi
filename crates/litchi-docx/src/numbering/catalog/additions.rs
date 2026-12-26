//! Several new definitions and instances in one splice.

use std::collections::HashSet;

use super::{Catalog, NewAbstractNum, NewNum};
use crate::error::Result;
use crate::part_scan;

impl Catalog {
    /// The payload with `definitions` and then `nums` added after the ones
    /// in the part. `None` when one of them has no identifier or one in use,
    /// or an instance names no definition.
    pub(crate) fn with_lists_added(
        &self,
        definitions: &[NewAbstractNum],
        nums: &[NewNum],
    ) -> Result<Option<Vec<u8>>> {
        let prefix = self.prefix()?;
        let mut known: HashSet<u32> = self.abstracts.iter().map(|old| old.id).collect();
        let mut added = Vec::new();
        for definition in definitions {
            let Some(id) = definition.id.filter(|id| known.insert(*id)) else {
                return Ok(None);
            };
            added.append(&mut definition.element(&prefix, id, self.strict)?);
        }
        let mut taken: HashSet<u32> = self.nums.iter().map(|old| old.id).collect();
        let mut instances = Vec::new();
        for num in nums {
            let Some(id) = num.id.filter(|id| *id != 0 && taken.insert(*id)) else {
                return Ok(None);
            };
            if !known.contains(&num.abstract_num_id) {
                return Ok(None);
            }
            instances.append(&mut num.element(&prefix, id));
        }
        let first = self.insertion_anchor(b"abstractNum", &[b"num", b"numIdMacAtCleanup"])?;
        let second = self.insertion_anchor(b"num", &[b"numIdMacAtCleanup"])?;
        Ok(Some(match (first, second) {
            (Some(first), Some(second)) if first <= second => {
                let xml = part_scan::splice(&self.xml, second, second, &instances);
                part_scan::splice(&xml, first, first, &added)
            },
            (None, _) => {
                added.append(&mut instances);
                self.inserted(None, &added)?
            },
            _ => return Ok(None),
        }))
    }
}
