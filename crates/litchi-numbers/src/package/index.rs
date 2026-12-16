//! Compact package-local object lookup for the Numbers adapter.

use std::mem::size_of;

use litchi_iwa_core::RawMessage;

use super::{Components, Error, Result, SemanticLimitKind, SemanticPath};

#[derive(Debug, Clone, Copy)]
pub(super) struct Entry {
    identifier: u64,
}

impl Entry {
    pub(super) const fn id(self) -> u64 {
        self.identifier
    }
}

/// A borrowed native object selected through the package-local index.
#[derive(Debug, Clone, Copy)]
pub(super) struct Resolved<'a> {
    pub(super) messages: &'a [RawMessage],
    pub(super) component_index: usize,
    pub(super) object_index: usize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ObjectLocator {
    identifier: u64,
    component: u32,
    object: u32,
}

#[derive(Debug)]
pub(super) struct Index {
    locators: Box<[ObjectLocator]>,
    // Keep the message type and a compact index into the sorted locators.
    // Object identities need only one stored copy.
    primary_entries: Box<[(u32, u32)]>,
    /// Number of physical objects scanned while constructing this index.
    ///
    /// Some native Numbers packages retain exact aliases of one object in
    /// more than one component.  Those aliases are coalesced in `locators`
    /// so the bare-id resolver remains unambiguous, but they still count
    /// toward package ceilings and transaction accounting.
    physical_object_count: usize,
}

impl Index {
    pub(super) fn from_components(components: &Components, max_objects: usize) -> Result<Self> {
        let object_count = components
            .iter_objects()
            .try_fold(0usize, |count, _object| {
                count.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Numbers object count overflows usize".to_owned())
                })
            })?;
        if object_count > max_objects {
            return Err(Error::SemanticLimit {
                kind: SemanticLimitKind::Objects,
                observed: object_count,
                maximum: max_objects,
                path: SemanticPath::Package,
            });
        }

        let mut locators = Vec::new();
        locators.try_reserve_exact(object_count).map_err(|_error| {
            Error::Common(litchi_iwa_common::Error::Allocation {
                resource: "Numbers object locators",
                amount: object_count,
            })
        })?;
        let mut primary_entries = Vec::new();
        primary_entries
            .try_reserve_exact(object_count)
            .map_err(|_error| {
                Error::Common(litchi_iwa_common::Error::Allocation {
                    resource: "Numbers primary object types",
                    amount: object_count,
                })
            })?;

        for (component_index, component_entry) in components.catalog().iter().enumerate() {
            let component = u32::try_from(component_index).map_err(|_error| {
                Error::InvalidFormat("Numbers component count exceeds compact indexing".to_owned())
            })?;
            for (object_index, object_entry) in component_entry.archive().objects.iter().enumerate()
            {
                let identifier = object_entry.archive_info.identifier.ok_or_else(|| {
                    Error::InvalidFormat("Numbers IWA object has no identifier".to_owned())
                })?;
                if identifier == 0 {
                    return Err(Error::InvalidFormat(
                        "Numbers IWA object uses the null identifier".to_owned(),
                    ));
                }
                let object = u32::try_from(object_index).map_err(|_error| {
                    Error::InvalidFormat(
                        "Numbers component object count exceeds compact indexing".to_owned(),
                    )
                })?;
                locators.push(ObjectLocator {
                    identifier,
                    component,
                    object,
                });
            }
        }

        // Keep the resolver keyed by the historical bare object identifier,
        // but admit only exact source-authoritative cross-component aliases.
        // Sorting by every locator component makes the retained representative
        // deterministic without introducing a component-qualified public ID.
        locators.sort_unstable_by_key(|locator| {
            (locator.identifier, locator.component, locator.object)
        });
        if locators.windows(2).any(|pair| {
            pair[0].identifier == pair[1].identifier && pair[0].component == pair[1].component
        }) {
            return Err(Error::InvalidFormat(
                "Numbers package contains duplicate object identities in one component".to_owned(),
            ));
        }
        let mut unique_count = 0;
        for position in 0..locators.len() {
            let locator = locators[position];
            if unique_count != 0 && locators[unique_count - 1].identifier == locator.identifier {
                let canonical = locators[unique_count - 1];
                let canonical_object = object_for_locator(components, canonical)?;
                let alias_object = object_for_locator(components, locator)?;
                if !canonical_object.same_content_ignoring_offsets(alias_object) {
                    return Err(Error::InvalidFormat(
                        "Numbers package contains divergent duplicate object identities".to_owned(),
                    ));
                }
                continue;
            }
            locators[unique_count] = locator;
            unique_count += 1;
        }
        locators.truncate(unique_count);

        // Alias entries have identical payload semantics, so expose one
        // primary type candidate per resolved bare identifier as well.
        for (position, locator) in locators.iter().enumerate() {
            let object = object_for_locator(components, *locator)?;
            if let Some(message) = object.messages.first() {
                let position = u32::try_from(position).map_err(|_| {
                    Error::InvalidFormat("Numbers object index exceeds u32".to_owned())
                })?;
                primary_entries.push((message.type_, position));
            }
        }
        primary_entries.sort_unstable();
        Ok(Self {
            locators: locators.into_boxed_slice(),
            primary_entries: primary_entries.into_boxed_slice(),
            physical_object_count: object_count,
        })
    }

    pub(super) fn object_count(&self) -> usize {
        self.physical_object_count
    }

    /// Conservative comparison work for one binary object-identifier lookup.
    ///
    /// Lookup work is based on unique locators: exact physical aliases are
    /// coalesced before any bare-ID lookup is performed.
    pub(super) const fn lookup_work(&self) -> usize {
        comparison_work(self.locators.len())
    }

    /// Conservative allocation/population/sort cost for rebuilding this index.
    ///
    /// The population and sort terms use the physical object count, including
    /// aliases that are later coalesced.  Reopening the package separately
    /// charges the source-authoritative component/message bytes inspected by
    /// alias-content comparisons; this method accounts for index structure
    /// and comparison topology only.
    pub(super) fn rebuild_work(&self) -> usize {
        let object_count = self.physical_object_count;
        let allocation = object_count
            .saturating_mul(size_of::<ObjectLocator>().saturating_add(size_of::<(u32, u32)>()));
        let comparison_work = comparison_work(object_count);
        let populate_and_sort = object_count
            .saturating_mul(comparison_work)
            .saturating_mul(2)
            .saturating_add(object_count);
        allocation.saturating_add(populate_and_sort)
    }

    pub(super) fn iter_entries_by_type(
        &self,
        message_type: u32,
    ) -> impl ExactSizeIterator<Item = Entry> + '_ {
        let start = self
            .primary_entries
            .partition_point(|entry| entry.0 < message_type);
        let end = self
            .primary_entries
            .partition_point(|entry| entry.0 <= message_type);
        self.primary_entries[start..end]
            .iter()
            .map(|&(_, position)| Entry {
                identifier: self.locators[position as usize].identifier,
            })
    }

    pub(super) fn resolve_ref<'a>(
        &self,
        components: &'a Components,
        identifier: u64,
    ) -> Result<Option<Resolved<'a>>> {
        self.resolve_ref_id(components, identifier)
    }

    pub(super) fn resolve_ref_id<'a>(
        &self,
        components: &'a Components,
        identifier: u64,
    ) -> Result<Option<Resolved<'a>>> {
        let Ok(position) = self
            .locators
            .binary_search_by_key(&identifier, |locator| locator.identifier)
        else {
            return Ok(None);
        };
        let locator = self.locators[position];
        let component_index = usize::try_from(locator.component).map_err(|_error| {
            Error::InvalidFormat("Numbers object locator is invalid".to_owned())
        })?;
        let object_index = usize::try_from(locator.object).map_err(|_error| {
            Error::InvalidFormat("Numbers object locator is invalid".to_owned())
        })?;
        let object = object_for_locator(components, locator)?;
        Ok(Some(Resolved {
            messages: &object.messages,
            component_index,
            object_index,
        }))
    }
}

/// Return a bounded logarithmic comparison estimate for sorting/searching a
/// collection of `object_count` entries.  A non-empty minimum keeps every
/// index operation visible to the transaction budget.
const fn comparison_work(object_count: usize) -> usize {
    if object_count <= 1 {
        return 1;
    }
    usize::BITS
        .saturating_sub((object_count - 1).leading_zeros())
        .saturating_add(1) as usize
}

fn object_for_locator(
    components: &Components,
    locator: ObjectLocator,
) -> Result<&litchi_iwa_core::ArchiveObject> {
    let component_index = usize::try_from(locator.component)
        .map_err(|_error| Error::InvalidFormat("Numbers object locator is invalid".to_owned()))?;
    let object_index = usize::try_from(locator.object)
        .map_err(|_error| Error::InvalidFormat("Numbers object locator is invalid".to_owned()))?;
    components
        .catalog()
        .get_index(component_index)
        .and_then(|component| component.archive().objects.get(object_index))
        .ok_or_else(|| Error::InvalidFormat("Numbers object locator is invalid".to_owned()))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn index(unique_objects: usize, physical_objects: usize) -> Index {
        Index {
            locators: (0..unique_objects)
                .map(|object| ObjectLocator {
                    identifier: object as u64 + 1,
                    component: 0,
                    object: object as u32,
                })
                .collect::<Vec<_>>()
                .into_boxed_slice(),
            primary_entries: Vec::new().into_boxed_slice(),
            physical_object_count: physical_objects,
        }
    }

    #[test]
    fn rebuild_work_counts_physical_aliases_while_lookup_work_stays_unique() {
        let unique = index(1, 1);
        let aliased = index(1, 32);

        assert_eq!(unique.lookup_work(), aliased.lookup_work());
        assert!(aliased.rebuild_work() > unique.rebuild_work());
        assert_eq!(comparison_work(0), 1);
        assert_eq!(comparison_work(1), 1);
        assert!(comparison_work(32) > comparison_work(1));
    }
}
