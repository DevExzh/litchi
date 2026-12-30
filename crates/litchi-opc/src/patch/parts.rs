//! Reversible part states shared by semantic and publication-aware graph patches.

use std::sync::Arc;

use super::{PatchError, PublicationPolicy, RelationshipState};
use crate::{BlobPart, OpcError, OpcPackage, PackURI, Part, Result};

/// Read a part, treating only a missing name as absence.
///
/// # Errors
/// Propagates any payload read failure.
pub fn optional_part<'a>(package: &'a OpcPackage, name: &PackURI) -> Result<Option<&'a dyn Part>> {
    match package.get_part(name) {
        Ok(part) => Ok(Some(part)),
        Err(OpcError::PartNotFound(_)) => Ok(None),
        Err(error) => Err(error),
    }
}

/// Compare typed parts and the retained XML of their relationship members.
///
/// # Errors
/// Propagates a failure to compare retained relationship sources.
pub fn same_part(
    before_package: &OpcPackage,
    before: &dyn Part,
    after_package: &OpcPackage,
    after: &dyn Part,
) -> Result<bool> {
    Ok(before.content_type() == after.content_type()
        && {
            let (left, right) = (before.blob(), after.blob());
            std::ptr::eq(left, right) || left == right
        }
        && before.rels().same_entries(after.rels())
        && before_package.same_retained_relationships(after_package, before.partname())?)
}

/// The exact state of one part, sharing the payload with its source.
#[derive(Debug, Clone)]
pub struct PartState {
    /// Declared content type.
    pub content_type: String,
    /// Admitted payload.
    pub blob: Arc<Vec<u8>>,
    /// Typed edges and their publication state.
    pub relationships: RelationshipState,
}

impl PartialEq for PartState {
    fn eq(&self, other: &Self) -> bool {
        self.content_type == other.content_type
            && (Arc::ptr_eq(&self.blob, &other.blob) || self.blob == other.blob)
            && self.relationships == other.relationships
    }
}
impl Eq for PartState {}

impl PartState {
    /// Capture a decoded part and its relationship member.
    ///
    /// # Errors
    /// Propagates failures reading or authoring the relationship member.
    pub fn read(package: &OpcPackage, part: &dyn Part, policy: PublicationPolicy) -> Result<Self> {
        Ok(Self {
            content_type: part.content_type().to_owned(),
            blob: part.blob_arc(),
            relationships: RelationshipState::capture(
                package,
                part.partname(),
                part.rels(),
                policy,
            )?,
        })
    }

    fn matches(&self, package: &OpcPackage, part: &dyn Part) -> Result<bool> {
        Ok(self.content_type == part.content_type()
            && {
                let blob = part.blob();
                std::ptr::eq(self.blob.as_slice(), blob) || self.blob.as_slice() == blob
            }
            && self
                .relationships
                .matches(package, part.partname(), part.rels())?)
    }

    fn to_part(&self, name: PackURI) -> Result<BlobPart> {
        let mut part =
            BlobPart::new_shared(name, self.content_type.clone(), Arc::clone(&self.blob));
        self.relationships.add_relationships(part.rels_mut())?;
        Ok(part)
    }
}

/// A reversible change to one stored part. Absence records an addition or deletion.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PartChange<S = PartState> {
    /// Physical name of the member.
    pub name: PackURI,
    /// State required for replay.
    pub before: Option<S>,
    /// State installed on replay.
    pub after: Option<S>,
}

impl<S: Clone> PartChange<S> {
    /// Exchange the endpoints, preserving the stored name.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            name: self.name.clone(),
            before: self.after.clone(),
            after: self.before.clone(),
        }
    }
}

impl<S> PartChange<S> {
    pub(super) fn check_with(
        &self,
        source: &OpcPackage,
        matches: impl FnOnce(&S, &dyn Part) -> Result<bool>,
    ) -> std::result::Result<(), PatchError> {
        let matches = match (&self.before, optional_part(source, &self.name)?) {
            (Some(state), Some(part)) => matches(state, part)?,
            (None, None) => true,
            _ => false,
        };
        if !matches {
            return Err(PatchError::Conflict);
        }
        Ok(())
    }
}

impl PartChange {
    /// Whether replay can keep the existing part's publication metadata.
    #[must_use]
    pub fn payload_only(&self) -> bool {
        matches!((&self.before, &self.after), (Some(before), Some(after))
            if before.content_type == after.content_type
            && before.relationships.payload_only(&after.relationships))
    }

    /// Whether the recipient holds this change's required before state.
    ///
    /// # Errors
    /// Reports a conflict on mismatch or a package error on read failure.
    pub fn check(&self, source: &OpcPackage) -> std::result::Result<(), PatchError> {
        self.check_with(source, |before, part| before.matches(source, part))
    }

    /// Replay independent changes with one source revocation for the parts
    /// that disappear. Each stored name must occur only once.
    ///
    /// # Errors
    /// As for [`Self::apply_to`], discard the candidate on failure.
    pub fn apply_all_to(changes: &[Self], target: &mut OpcPackage) -> Result<()> {
        let mut removed = Vec::new();
        for change in changes {
            if change.before.is_some() && change.after.is_none() {
                removed.push(change.name.clone());
            } else {
                change.apply_to(target)?;
            }
        }
        target.remove_parts(&removed);
        Ok(())
    }

    /// Apply to a detached candidate after checking all before states.
    ///
    /// # Errors
    /// Returns a package error if a part or relationship cannot be installed.
    /// Discard the candidate on failure.
    pub fn apply_to(&self, target: &mut OpcPackage) -> Result<()> {
        if self.payload_only()
            && let Some(after) = &self.after
        {
            target
                .get_part_mut(&self.name)?
                .set_blob_shared(Arc::clone(&after.blob));
            return Ok(());
        }
        if self.before.is_some() {
            target.remove_part(&self.name);
        }
        if let Some(after) = &self.after {
            target.add_part(Box::new(after.to_part(self.name.clone())?));
            after.relationships.restore_part(target, &self.name)?;
        }
        Ok(())
    }
}
