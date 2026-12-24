//! The staged part-level engine behind the package-scoped edit families.
//!
//! [`Staged`] holds one immutable [`Package`] and a staged copy of its OPC
//! graph. A family runs its typed graph operations on the staged copy and
//! commits: [`PartPatch`] captures the exact before and after state (content
//! type, payload and relationships) of every part the operations added,
//! changed or removed, plus the package-level relationships, and an
//! unchanged staging publishes the source package itself, so an exact no-op
//! keeps every byte and every signature. The source package never changes.
//!
//! The families built on it expose the shared transaction-family shape through [`family!`]:
//! `x::{Edit, Patch, Commit, Diagnostics, Error, LimitKind}`,
//! `Package::edit_x()` and `Package::apply_x(&Patch)`.

use std::sync::Arc;

use litchi_opc::patch::{
    PartChange as Delta, PartState as State, PatchError, RelationshipPolicy, RelationshipState,
    optional_part, same_part,
};
use litchi_opc::{OpcPackage, PackURI, Part, SourceLimitKind};

use crate::{Error, Package, Result};

fn source_limit(kind: SourceLimitKind, observed: u64, maximum: u64) -> Error {
    Error::Opc(litchi_opc::OpcError::Limit {
        kind,
        observed,
        maximum,
    })
}

fn check_source_limit(kind: SourceLimitKind, observed: usize, maximum: u64) -> Result<()> {
    let observed = u64::try_from(observed).unwrap_or(u64::MAX);
    if observed > maximum {
        return Err(source_limit(kind, observed, maximum));
    }
    Ok(())
}

fn check_source_limit_u64(kind: SourceLimitKind, observed: u64, maximum: u64) -> Result<()> {
    if observed > maximum {
        return Err(source_limit(kind, observed, maximum));
    }
    Ok(())
}

/// Compact manifest state. Canonical structural output is reconstructible
/// from the typed graph. Only an explicit lexical patch needs an exact digest
/// of a canonical base; producer source bytes always remain exact images.
#[derive(Debug, Clone)]
struct ContentTypesImage {
    retained: Option<Arc<Vec<u8>>>,
    exact_canonical: Option<[u8; 32]>,
}

impl ContentTypesImage {
    fn new(package: &OpcPackage) -> Result<Self> {
        Ok(Self {
            retained: package.retained_content_types_xml()?,
            exact_canonical: None,
        })
    }

    fn bind_exact(&mut self, package: &OpcPackage) -> Result<()> {
        use sha2::Digest as _;
        if self.retained.is_none() {
            let bytes = package.authored_content_types_xml(package.read_limits())?;
            self.exact_canonical = Some(sha2::Sha256::digest(&*bytes).into());
        }
        Ok(())
    }

    fn publication_bytes(package: &OpcPackage) -> Result<Arc<Vec<u8>>> {
        match package.retained_content_types_xml()? {
            Some(bytes) => Ok(bytes),
            None => Ok(package.authored_content_types_xml(package.read_limits())?),
        }
    }

    fn matches_view(&self, package: &OpcPackage) -> Result<bool> {
        use sha2::Digest as _;
        if let Some(expected) = &self.retained {
            return Ok(*expected == Self::publication_bytes(package)?);
        }
        if let Some(expected) = self.exact_canonical {
            let bytes = Self::publication_bytes(package)?;
            let digest: [u8; 32] = sha2::Sha256::digest(&*bytes).into();
            return Ok(digest == expected);
        }
        // A structural patch composes with unrelated typed graph changes.
        // A reopened canonical artifact is equivalent to an authored view.
        match package.retained_content_types_xml()? {
            None => Ok(true),
            Some(bytes) => Ok(bytes == package.authored_content_types_xml(package.read_limits())?),
        }
    }

    fn bytes_for(&self, package: &OpcPackage) -> Result<Arc<Vec<u8>>> {
        use sha2::Digest as _;
        if let Some(bytes) = &self.retained {
            return Ok(Arc::clone(bytes));
        }
        let bytes = package.authored_content_types_xml(package.read_limits())?;
        if let Some(expected) = self.exact_canonical {
            let digest: [u8; 32] = sha2::Sha256::digest(&*bytes).into();
            if digest != expected {
                return Err(Error::PatchConflict);
            }
        }
        Ok(bytes)
    }
}

impl PartialEq for ContentTypesImage {
    fn eq(&self, other: &Self) -> bool {
        self.retained == other.retained && self.exact_canonical == other.exact_canonical
    }
}
impl Eq for ContentTypesImage {}

/// The exact, reversible part-level change of one staged edit.
#[derive(Debug, Clone, Default)]
pub(crate) struct PartPatch {
    deltas: Vec<Delta>,
    root: Option<(RelationshipState, RelationshipState)>,
    content_types: Option<(ContentTypesImage, ContentTypesImage)>,
    exact_content_types: bool,
    /// Lazily cached complete-content identity of the recorded no-op base.
    /// It is empty for a cold no-op commit and is filled by the first
    /// independent replay, so repeated cross-owner replays do not fingerprint
    /// the patch owner again. Non-noop patches never consult the cell.
    base_revision: Arc<std::sync::OnceLock<[u8; 32]>>,
    /// The immutable graph that supplied an exact no-op's base. Keeping this
    /// owner preserves a pointer-identity fast path without forcing a cold
    /// first commit to fingerprint the whole package; independent recipients
    /// are still checked by content when they do not share this graph.
    base_owner: Option<Arc<OpcPackage>>,
    /// Aggregate admitted payload bytes captured while the before/after
    /// graphs are already being walked. Replay uses these metrics instead of
    /// rescanning unchanged recipient parts.
    part_bytes_before: u64,
    part_bytes_after: u64,
    /// Payload bytes in the changed-part write set only. These are the
    /// replay delta; the full before/after totals above are ingress metrics.
    changed_part_bytes_before: u64,
    changed_part_bytes_after: u64,
}

impl PartialEq for PartPatch {
    fn eq(&self, other: &Self) -> bool {
        self.deltas == other.deltas
            && self.root == other.root
            && self.content_types == other.content_types
            && self.exact_content_types == other.exact_content_types
            && self.base_revision.get() == other.base_revision.get()
            && match (&self.base_owner, &other.base_owner) {
                (None, None) => true,
                (Some(left), Some(right)) => Arc::ptr_eq(left, right),
                _ => false,
            }
            && self.part_bytes_before == other.part_bytes_before
            && self.part_bytes_after == other.part_bytes_after
            && self.changed_part_bytes_before == other.changed_part_bytes_before
            && self.changed_part_bytes_after == other.changed_part_bytes_after
    }
}

impl Eq for PartPatch {}

impl PartPatch {
    pub(crate) fn is_noop(&self) -> bool {
        self.deltas.is_empty() && self.root.is_none() && self.content_types.is_none()
    }

    pub(crate) fn inverse(&self) -> Self {
        Self {
            deltas: self.deltas.iter().map(Delta::inverse).collect(),
            root: self
                .root
                .as_ref()
                .map(|(before, after)| (after.clone(), before.clone())),
            exact_content_types: self.exact_content_types,
            content_types: self
                .content_types
                .as_ref()
                .map(|(before, after)| (after.clone(), before.clone())),
            part_bytes_before: self.part_bytes_after,
            part_bytes_after: self.part_bytes_before,
            changed_part_bytes_before: self.changed_part_bytes_after,
            changed_part_bytes_after: self.changed_part_bytes_before,
            base_revision: Arc::clone(&self.base_revision),
            base_owner: self.base_owner.clone(),
        }
    }

    fn base_matches_noop(&self, package: &Package) -> Result<bool> {
        let Some(owner) = self.base_owner.as_ref() else {
            return Ok(false);
        };
        if Arc::ptr_eq(owner, &package.opc) {
            return Ok(true);
        }
        let base_revision = match self.base_revision.get().copied() {
            Some(revision) => revision,
            None => {
                let revision = crate::opened::package_fingerprint_with_memo(owner, None)?.0;
                let _ = self.base_revision.set(revision);
                revision
            },
        };
        Ok(package.content_revision()? == base_revision)
    }

    /// Bind an exact no-op to the visible content it was captured from.
    ///
    /// This is deliberately done only once the patch is known to be a no-op;
    /// ordinary changed patches retain their O(affected) replay path.
    pub(crate) fn bind_noop_identity(&mut self, package: &Package) -> Result<()> {
        debug_assert!(self.is_noop());
        self.base_revision = Arc::new(std::sync::OnceLock::new());
        if let Some(revision) = package.cached_content_revision() {
            let _ = self.base_revision.set(revision);
        }
        self.base_owner = Some(Arc::clone(&package.opc));
        self.part_bytes_before = package.part_bytes;
        self.part_bytes_after = package.part_bytes;
        self.changed_part_bytes_before = 0;
        self.changed_part_bytes_after = 0;
        Ok(())
    }

    /// Capture every part that differs between `before` and `after`.
    ///
    /// The staged graph is a clone of the source, so an untouched part shares
    /// its payload allocation and compares by pointer; only touched parts are
    /// compared by value.
    pub(crate) fn capture(before: &Arc<OpcPackage>, after: &Arc<OpcPackage>) -> Result<Self> {
        // One commit changes at most as many parts as the package's source
        // limits admit.
        let maximum = before.read_limits().max_parts();
        let mut deltas = Vec::new();
        let mut part_bytes_before = 0_u64;
        let mut part_bytes_after = 0_u64;
        let mut push = |delta: Delta| -> Result<()> {
            if delta.before == delta.after {
                return Ok(());
            }
            if deltas.len() >= maximum {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::Parts,
                    observed: deltas.len().checked_add(1).unwrap_or(usize::MAX),
                    maximum,
                });
            }
            deltas.push(delta);
            Ok(())
        };
        for part in before.try_iter_parts() {
            let part = part?;
            check_source_limit(
                SourceLimitKind::PartBytes,
                part.blob().len(),
                before.read_limits().max_part_bytes(),
            )?;
            part_bytes_before = part_bytes_before
                .checked_add(u64::try_from(part.blob().len()).unwrap_or(u64::MAX))
                .ok_or_else(|| {
                    source_limit(
                        SourceLimitKind::TotalPartBytes,
                        u64::MAX,
                        before.read_limits().max_total_part_bytes(),
                    )
                })?;
            let name = part.partname();
            match optional_part(after, name)? {
                Some(other) if same_part(before, part, after, other)? => {},
                other => push(Delta {
                    name: name.clone(),
                    before: Some(State::read(before, part, RelationshipPolicy::Published)?),
                    after: other
                        .map(|part| State::read(after, part, RelationshipPolicy::Published))
                        .transpose()?,
                })?,
            }
        }
        for part in after.try_iter_parts() {
            let part = part?;
            check_source_limit(
                SourceLimitKind::PartBytes,
                part.blob().len(),
                after.read_limits().max_part_bytes(),
            )?;
            part_bytes_after = part_bytes_after
                .checked_add(u64::try_from(part.blob().len()).unwrap_or(u64::MAX))
                .ok_or_else(|| {
                    source_limit(
                        SourceLimitKind::TotalPartBytes,
                        u64::MAX,
                        after.read_limits().max_total_part_bytes(),
                    )
                })?;
            if optional_part(before, part.partname())?.is_none() {
                push(Delta {
                    name: part.partname().clone(),
                    before: None,
                    after: Some(State::read(after, part, RelationshipPolicy::Published)?),
                })?;
            }
        }
        check_source_limit(
            SourceLimitKind::Parts,
            before.part_count(),
            before.read_limits().max_parts() as u64,
        )?;
        check_source_limit(
            SourceLimitKind::Parts,
            after.part_count(),
            after.read_limits().max_parts() as u64,
        )?;
        check_source_limit_u64(
            SourceLimitKind::TotalPartBytes,
            part_bytes_before,
            before.read_limits().max_total_part_bytes(),
        )?;
        check_source_limit_u64(
            SourceLimitKind::TotalPartBytes,
            part_bytes_after,
            after.read_limits().max_total_part_bytes(),
        )?;
        deltas.sort_unstable_by(|left, right| left.name.as_str().cmp(right.name.as_str()));
        let mut changed_part_bytes_before = 0_u64;
        let mut changed_part_bytes_after = 0_u64;
        for delta in &deltas {
            if let Some(before) = &delta.before {
                changed_part_bytes_before = changed_part_bytes_before
                    .checked_add(u64::try_from(before.blob.len()).unwrap_or(u64::MAX))
                    .ok_or_else(|| {
                        Error::internal(
                            "PartPatch::capture",
                            "changed before-part payload aggregate overflows u64",
                        )
                    })?;
            }
            if let Some(after) = &delta.after {
                changed_part_bytes_after = changed_part_bytes_after
                    .checked_add(u64::try_from(after.blob.len()).unwrap_or(u64::MAX))
                    .ok_or_else(|| {
                        Error::internal(
                            "PartPatch::capture",
                            "changed after-part payload aggregate overflows u64",
                        )
                    })?;
            }
        }
        let root = RelationshipState::root(before, after, RelationshipPolicy::Published)?;
        let changes_types = deltas
            .iter()
            .any(|delta| match (&delta.before, &delta.after) {
                (Some(before), Some(after)) => before.content_type != after.content_type,
                _ => true,
            });
        let mut content_types = if changes_types || !before.same_retained_content_types(after)? {
            let pair = (
                ContentTypesImage::new(before)?,
                ContentTypesImage::new(after)?,
            );
            (changes_types || !pair.0.matches_view(after)?).then_some(pair)
        } else {
            None
        };
        let exact_content_types = content_types.as_ref().is_some_and(|(_, image)| {
            image.retained.is_some()
                && before.content_types_source_bytes() != after.content_types_source_bytes()
        });
        if exact_content_types && let Some((old, new)) = &mut content_types {
            old.bind_exact(before)?;
            new.bind_exact(after)?;
        }
        Ok(Self {
            deltas,
            root,
            content_types,
            exact_content_types,
            base_revision: Arc::new(std::sync::OnceLock::new()),
            base_owner: None,
            part_bytes_before,
            part_bytes_after,
            changed_part_bytes_before,
            changed_part_bytes_after,
        })
    }

    /// Replay onto `package`, refusing a package that is not the patch's
    /// before state.
    pub(crate) fn apply(&self, package: &Package, operation: &'static str) -> Result<Package> {
        self.apply_inner(package, operation, None)
    }

    /// Replay with a family-owned semantic validator for changed payloads.
    ///
    /// The generic replay engine still owns before-state matching, exact
    /// patch scope, and atomic target construction. A family can additionally
    /// validate only the payloads whose bytes changed, using the recipient's
    /// retained semantic policy, before the target is published.
    pub(crate) fn apply_with_replay_validation(
        &self,
        package: &Package,
        operation: &'static str,
        mut validate: impl FnMut(&Package, &OpcPackage, &Self) -> Result<()>,
    ) -> Result<Package> {
        self.apply_inner(package, operation, Some(&mut validate))
    }

    fn apply_inner(
        &self,
        package: &Package,
        operation: &'static str,
        validate: Option<&mut dyn FnMut(&Package, &OpcPackage, &Self) -> Result<()>>,
    ) -> Result<Package> {
        if self.is_noop() {
            if !self.base_matches_noop(package)? {
                return Err(Error::PatchConflict);
            }
            return Ok(package.duplicate());
        }
        package.ensure_plain_mutation(operation)?;
        let source = &package.opc;
        if let Some((before, _)) = &self.root {
            if !before.matches_root(source)? {
                return Err(Error::PatchConflict);
            }
        }
        for delta in &self.deltas {
            delta.check(source).map_err(|error| match error {
                PatchError::Conflict => Error::PatchConflict,
                PatchError::Opc(error) => Error::from(error),
            })?;
        }
        crate::package::signature::refuse_signed_change(source)?;
        let part_bytes = self.validate_destination_source_limits(package)?;
        let mut target = (**source).clone();
        for delta in &self.deltas {
            delta.apply_to(&mut target)?;
        }
        if let Some((before, after)) = &self.root {
            before.apply_root(after, &mut target)?;
        }
        if let Some((before, after)) = &self.content_types {
            let limits = target.read_limits();
            // Ordinary structural patches compose with unrelated changes.
            // An explicit raw manifest replacement has an exact byte guard
            // in both directions, even when parts changed in the same edit.
            let needs_restore = self.exact_content_types
                || after.retained.as_ref().is_some_and(|expected| {
                    target.content_types_source_bytes().as_ref() != Some(expected)
                });
            if needs_restore {
                if before.matches_view(source)? {
                    let current = ContentTypesImage::publication_bytes(&target)?;
                    let replacement = after.bytes_for(&target)?;
                    if current != replacement {
                        target.try_replace_content_types_bytes(&current, replacement, limits)?;
                    }
                } else if self.exact_content_types {
                    return Err(Error::PatchConflict);
                }
            }
        }
        if let Some(validate) = validate {
            validate(package, &target, self)?;
        }
        let replay_index = self.replay_index_after(package, &target)?;
        crate::package::signature::settle_unsigned_change(&mut target)?;
        Ok(package.derive_with_part_bytes_and_replay_index(target, part_bytes, replay_index))
    }

    /// Admit the replay candidate against the recipient's physical part
    /// policy before cloning or mutating the target graph. Existing source
    /// parts were admitted at ingress, and the candidate aggregate was
    /// captured with the patch's already-required before/after walks, so
    /// replay stays proportional to the write set rather than rescanning the
    /// recipient.
    fn validate_destination_source_limits(&self, package: &Package) -> Result<u64> {
        let source = &package.opc;
        let limits = source.read_limits();
        let mut part_count = source.part_count();
        for delta in &self.deltas {
            match (&delta.before, &delta.after) {
                (None, Some(after)) => {
                    part_count = part_count.checked_add(1).ok_or_else(|| {
                        source_limit(SourceLimitKind::Parts, u64::MAX, limits.max_parts() as u64)
                    })?;
                    check_source_limit(
                        SourceLimitKind::PartBytes,
                        after.blob.len(),
                        limits.max_part_bytes(),
                    )?;
                },
                (Some(_), Some(after)) => {
                    check_source_limit(
                        SourceLimitKind::PartBytes,
                        after.blob.len(),
                        limits.max_part_bytes(),
                    )?;
                },
                (Some(_), None) => {
                    part_count = part_count.checked_sub(1).ok_or_else(|| {
                        source_limit(SourceLimitKind::Parts, 0, limits.max_parts() as u64)
                    })?;
                },
                (None, None) => {},
            }
        }
        check_source_limit(
            SourceLimitKind::Parts,
            part_count,
            limits.max_parts() as u64,
        )?;
        let part_bytes = package
            .part_bytes
            .checked_sub(self.changed_part_bytes_before)
            .ok_or_else(|| {
                source_limit(
                    SourceLimitKind::TotalPartBytes,
                    0,
                    limits.max_total_part_bytes(),
                )
            })?
            .checked_add(self.changed_part_bytes_after)
            .ok_or_else(|| {
                source_limit(
                    SourceLimitKind::TotalPartBytes,
                    u64::MAX,
                    limits.max_total_part_bytes(),
                )
            })?;
        check_source_limit_u64(
            SourceLimitKind::TotalPartBytes,
            part_bytes,
            limits.max_total_part_bytes(),
        )?;
        Ok(part_bytes)
    }

    /// Visit only added or byte-replaced parts in the assembled replay target.
    /// Relationship-only deltas are deliberately skipped so semantic replay
    /// checks do not turn a small patch into a package-wide scan.
    pub(crate) fn validate_changed_parts(
        &self,
        target: &OpcPackage,
        mut validate: impl FnMut(&PackURI, &dyn Part) -> Result<()>,
    ) -> Result<()> {
        for delta in &self.deltas {
            let Some(after) = &delta.after else {
                continue;
            };
            let payload_changed = match &delta.before {
                Some(before) => {
                    before.content_type != after.content_type || before.blob != after.blob
                },
                None => true,
            };
            if !payload_changed {
                continue;
            }
            validate(&delta.name, target.get_part(&delta.name)?)?;
        }
        Ok(())
    }

    /// Admit changed PresentationML shape-owner parts under the recipient's
    /// selected shape profile. The write set is deliberately the only scan:
    /// unrelated opaque parts remain untouched and are not re-parsed during
    /// replay.
    pub(crate) fn validate_changed_shape_parts(
        &self,
        target: &OpcPackage,
        shape_limits: crate::shape::Limits,
    ) -> Result<()> {
        self.validate_changed_parts(target, |_, part| {
            if matches!(
                part.content_type(),
                litchi_opc::constants::content_type::PML_SLIDE
                    | litchi_opc::constants::content_type::PML_SLIDE_LAYOUT
                    | litchi_opc::constants::content_type::PML_SLIDE_MASTER
            ) {
                crate::shape::Scene::read(part.blob(), shape_limits).map(|_| ())
            } else {
                Ok(())
            }
        })
    }

    pub(crate) fn replay_index_after(
        &self,
        package: &Package,
        target: &OpcPackage,
    ) -> Result<Arc<crate::package::replay_index::ReplayIndex>> {
        let mut changed = Vec::new();
        changed
            .try_reserve(self.deltas.len())
            .map_err(|source| Error::Allocation {
                resource: "PPTX replay changed part index",
                source,
            })?;
        changed.extend(self.deltas.iter().map(|delta| delta.name.clone()));
        Ok(Arc::new(package.replay_index.update(
            &package.opc,
            target,
            &changed,
        )?))
    }

    pub(crate) fn touches_notes(&self, source: &OpcPackage, target: &OpcPackage) -> Result<bool> {
        for delta in &self.deltas {
            let old = optional_part(source, &delta.name)?;
            let new = optional_part(target, &delta.name)?;
            if old.as_ref().is_some_and(|part| {
                matches!(
                    part.content_type(),
                    litchi_opc::constants::content_type::PML_NOTES_SLIDE
                        | litchi_opc::constants::content_type::PML_NOTES_MASTER
                        | litchi_opc::constants::content_type::OFC_THEME
                )
            }) || new.as_ref().is_some_and(|part| {
                matches!(
                    part.content_type(),
                    litchi_opc::constants::content_type::PML_NOTES_SLIDE
                        | litchi_opc::constants::content_type::PML_NOTES_MASTER
                        | litchi_opc::constants::content_type::OFC_THEME
                )
            }) {
                return Ok(true);
            }
        }
        Ok(false)
    }
}

mod staged;
pub(crate) use staged::Staged;

/// The `Patch`, `Commit`, `Diagnostics`, `Error` and `LimitKind` members of
/// a family built on [`Staged`].
macro_rules! family {
    ($what:literal) => {
        pub use crate::Error;
        /// The canonical typed dimension used by this family error. Part
        /// edits currently emit the root `Parts` variant; the shared type is
        /// re-exported from the crate boundary so this family does not expose
        /// an unrelated `opened`-module alias.
        pub use crate::LimitKind;
        pub use litchi_core::edit::Diagnostics;

        #[doc = concat!("The result of a ", $what, " edit's `commit`: the new package, the patch and the diagnostics.")]
        pub type Commit = litchi_core::edit::Commit<crate::Package, Patch>;

        #[doc = concat!("The exact, reversible part-level change of a ", $what, " edit.")]
        #[derive(Debug, Clone, Default, PartialEq, Eq)]
        pub struct Patch(pub(crate) crate::part_edit::PartPatch);

        impl Patch {
            /// Whether the patch changes nothing.
            #[must_use]
            pub fn is_noop(&self) -> bool {
                self.0.is_noop()
            }

            /// The reverse patch.
            #[must_use]
            pub fn inverse(&self) -> Self {
                Self(self.0.inverse())
            }
        }

        pub(crate) fn commit_of(
            (package, patch): (crate::Package, crate::part_edit::PartPatch),
        ) -> Commit {
            let diagnostics = Diagnostics::new(!patch.is_noop());
            Commit::new(package, Patch(patch), diagnostics)
        }
    };
}

pub(crate) use family;

#[cfg(test)]
mod tests {
    use litchi_opc::{BlobPart, PackURI};

    #[test]
    fn replay_updates_the_retained_physical_aggregate_by_the_write_set_delta() {
        let base = crate::Package::new().expect("fresh package");
        let name = PackURI::new("/custom/aggregate.bin").expect("part URI");
        let payload = vec![0xA5; 37];
        let mut edit = base.edit_opc().expect("raw edit");
        edit.update(|opc| {
            opc.add_part(Box::new(BlobPart::new(
                name.clone(),
                "application/octet-stream".to_owned(),
                payload.clone(),
            )));
            Ok(())
        })
        .expect("stage part");
        let (published, patch) = edit.commit().expect("commit").into_parts();

        let replayed = base.apply_opc(&patch).expect("replay").into_package();
        assert_eq!(replayed.part_bytes, published.part_bytes);
        assert_eq!(replayed.part_bytes, base.part_bytes + payload.len() as u64);
    }

    #[test]
    fn noop_replay_requires_the_recorded_content_base() {
        let base = crate::Package::new().expect("fresh package");
        let (_published, patch) = base
            .edit_opc()
            .expect("raw edit")
            .commit()
            .expect("noop commit")
            .into_parts();

        // A cold no-op commit keeps only the owner handle.  It must not
        // fingerprint the whole package merely to record an exact no-op.
        assert!(base.cached_content_revision().is_none());
        assert!(patch.0.base_revision.get().is_none());

        let bytes = base.to_bytes().expect("serialize base");
        let equal = crate::Package::from_bytes(&bytes).expect("independent equal package");
        let _ = crate::opened::fingerprint_log::take();
        assert!(equal.apply_opc(&patch).is_ok());
        assert!(patch.0.base_revision.get().is_some());
        assert!(!crate::opened::fingerprint_log::take().is_empty());
        assert!(equal.apply_opc(&patch).is_ok());
        assert!(crate::opened::fingerprint_log::take().is_empty());

        let mut edit = base.edit_opc().expect("raw edit");
        edit.update(|opc| {
            opc.add_part(Box::new(BlobPart::new(
                PackURI::new("/custom/noop-conflict.bin").expect("part URI"),
                "application/octet-stream".to_owned(),
                vec![0x5A],
            )));
            Ok(())
        })
        .expect("stage different package");
        let (different, _) = edit.commit().expect("different commit").into_parts();
        assert!(matches!(
            different.apply_opc(&patch),
            Err(crate::Error::PatchConflict)
        ));
    }
}
