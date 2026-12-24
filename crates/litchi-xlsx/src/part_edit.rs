//! The staged part-level engine behind the package-scoped edit families.
//!
//! [`Staged`] owns one immutable [`Package`] (a reference-count clone) and,
//! from the first change on, a staged copy of its OPC graph: starting an edit
//! copies nothing. A family stages whole-part replacements, additions and
//! removals, or runs typed graph operations with [`Staged::update`], and
//! commits: [`PartPatch`] captures the exact before/after state (content
//! type, payload and relationships) of each changed part and of the
//! package-level relationships, and an unchanged staging returns the source
//! package itself, so an exact no-op keeps every byte. The source package
//! never changes.
//!
//! The families built on it ([`crate::conditional_formatting::edit`],
//! [`crate::data_validation::edit`], [`crate::auto_filter::edit`],
//! [`crate::workbook::comments::edit`], [`crate::drawing::edit`],
//! [`crate::opc`] and the package-level families) expose the shared transaction-family shape
//! through [`family!`]; the families whose replay payload is their own record
//! patch use [`record_family!`].

use std::collections::BTreeSet;

use litchi_opc::patch::ContentTypesChange;
use litchi_opc::patch::{
    PartChange as Delta, PartState as State, PatchError, RelationshipPolicy, RelationshipState,
    optional_part, same_part,
};
use litchi_opc::{OpcPackage, PackURI, Part};

use crate::Package;
use crate::error::{Error, Result, invalid};

pub(crate) use litchi_opc::patch::{internal_links, is_referenced};

/// Removal uses the stored member name, not an alias from a relationship.
pub(crate) fn remove_unreferenced(package: &mut OpcPackage, target: &PackURI) -> bool {
    if is_referenced(package, target) {
        return false;
    }
    let Some(part) = package.part_metadata(target) else {
        return false;
    };
    let stored = part.partname().clone();
    package.remove_part(&stored)
}

mod ownership;
pub(crate) use ownership::{exclusively_owned, exclusively_owned_drawing};

fn content_types_error(error: PatchError) -> Error {
    match error {
        PatchError::Conflict => Error::PatchConflict {
            part: "[Content_Types].xml".to_owned(),
        },
        PatchError::Opc(error) => Error::from(error),
    }
}

/// The exact, reversible part-level change of one staged edit.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct PartPatch {
    deltas: Vec<Delta>,
    root: Option<(RelationshipState, RelationshipState)>,
    content_types: Option<ContentTypesChange>,
}

/// Metadata-only admission for one part patch.  Whole-graph callers retain
/// the changed names so capture can materialize only those deltas after the
/// census, rather than walking every part a second time.
#[derive(Debug, Default)]
struct RetainedEstimate {
    bytes: usize,
    changed_names: BTreeSet<String>,
}

impl PartPatch {
    /// The sole part a single-part edit must recheck for exclusive ownership.
    pub(crate) fn single_part_name(&self) -> Option<&PackURI> {
        match self.deltas.as_slice() {
            [delta] => Some(&delta.name),
            _ => None,
        }
    }

    pub(crate) fn is_noop(&self) -> bool {
        self.deltas.is_empty() && self.root.is_none() && self.content_types.is_none()
    }

    /// The number of parts (and the package-level relationship set) the
    /// patch changes.
    pub(crate) fn parts(&self) -> usize {
        let changed = self.deltas.len() + usize::from(self.root.is_some());
        if changed == 0 {
            usize::from(self.content_types.is_some())
        } else {
            changed
        }
    }

    /// The semantic payload retained by this patch.
    ///
    /// This charge covers the exact part images, relationship fields and
    /// manifest bytes held by the reversible patch. It deliberately excludes
    /// allocator overhead and parser/cache state; callers charge package
    /// endpoints separately when they retain them alongside this patch.
    pub(crate) fn retained_bytes(&self) -> usize {
        // These fields are canonical strings copied with `str::to_owned` by
        // `State::read`; charge their logical bytes so the metadata-only
        // estimator below has the same definition without rebuilding them.
        // Blob and exact relationship-member images retain their Vec
        // capacities because those buffers are the native patch payload.
        fn root_bytes(root: &RelationshipState) -> usize {
            root.entry_bytes()
                .saturating_add(root.xml().map_or(0, |xml| xml.capacity()))
        }

        fn state_bytes(state: &State) -> usize {
            state
                .content_type
                .len()
                .saturating_add(state.blob.capacity())
                .saturating_add(root_bytes(&state.relationships))
        }

        self.deltas
            .iter()
            .fold(0usize, |total, delta| {
                total
                    .saturating_add(delta.name.as_str().len())
                    .saturating_add(delta.before.as_ref().map_or(0, state_bytes))
                    .saturating_add(delta.after.as_ref().map_or(0, state_bytes))
            })
            .saturating_add(self.root.as_ref().map_or(0, |(before, after)| {
                root_bytes(before).saturating_add(root_bytes(after))
            }))
            .saturating_add(
                self.content_types
                    .as_ref()
                    .map_or(0, ContentTypesChange::retained_bytes),
            )
    }

    /// Estimate the patch payload without constructing any patch-owned state.
    /// The estimate follows the same semantic fields as [`Self::retained_bytes`]
    /// and is used as the admission step immediately before capture.
    fn estimate_retained_bytes(
        before: &OpcPackage,
        after: &OpcPackage,
        names: &BTreeSet<String>,
        all: bool,
    ) -> Result<RetainedEstimate> {
        fn relationship_bytes(relationship: &litchi_opc::Relationship) -> usize {
            relationship
                .r_id()
                .len()
                .saturating_add(relationship.reltype().len())
                .saturating_add(relationship.target_ref().len())
        }

        fn relationship_image_bytes(package: &OpcPackage, owner: &PackURI) -> Result<usize> {
            if let Some((bytes, _)) = package.retained_relationships_xml(owner)? {
                return Ok(bytes.capacity());
            }
            // The OPC relationship planner exposes the exact canonical member
            // length without materializing the XML. This keeps admission
            // bounded by existing graph metadata and avoids both a second
            // source copy and an archive-size-based false refusal.
            Ok(package
                .plan_source_relationships(owner, package.read_limits())?
                .final_len())
        }

        fn state_bytes(package: &OpcPackage, part: &dyn Part) -> Result<usize> {
            Ok(part
                .content_type()
                .len()
                .saturating_add(part.blob_arc().capacity())
                .saturating_add(part.rels().iter().map(relationship_bytes).sum::<usize>())
                .saturating_add(relationship_image_bytes(package, part.partname())?))
        }

        let mut observed = 0usize;
        let mut changed_names = BTreeSet::new();
        let mut changes_types = false;
        {
            let mut add_delta = |name: &PackURI,
                                 before_part: Option<&dyn Part>,
                                 after_part: Option<&dyn Part>|
             -> Result<()> {
                let changed = match (before_part, after_part) {
                    (Some(before_part), Some(after_part)) => {
                        !same_part(before, before_part, after, after_part)?
                    },
                    (None, None) => false,
                    _ => true,
                };
                if changed {
                    changed_names.insert(name.as_str().to_owned());
                    if match (before_part, after_part) {
                        (Some(before_part), Some(after_part)) => {
                            before_part.content_type() != after_part.content_type()
                        },
                        (None, None) => false,
                        _ => true,
                    } {
                        changes_types = true;
                    }
                    observed = observed
                        .saturating_add(name.as_str().len())
                        .saturating_add(
                            before_part
                                .map(|part| state_bytes(before, part))
                                .transpose()?
                                .unwrap_or(0),
                        )
                        .saturating_add(
                            after_part
                                .map(|part| state_bytes(after, part))
                                .transpose()?
                                .unwrap_or(0),
                        );
                }
                Ok(())
            };

            if all {
                for part in before.try_iter_parts() {
                    let part = part?;
                    add_delta(
                        part.partname(),
                        Some(part),
                        optional_part(after, part.partname())?,
                    )?;
                }
                for part in after.try_iter_parts() {
                    let part = part?;
                    if optional_part(before, part.partname())?.is_none() {
                        add_delta(part.partname(), None, Some(part))?;
                    }
                }
            } else {
                for name in names {
                    let name =
                        PackURI::new(name.as_str()).map_err(|error| invalid(error.to_string()))?;
                    add_delta(
                        &name,
                        optional_part(before, &name)?,
                        optional_part(after, &name)?,
                    )?;
                }
            }
        }

        let root = PackURI::new("/").map_err(|error| invalid(error.to_string()))?;
        if !before.same_retained_relationships(after, &root)?
            || !before.rels().same_entries(after.rels())
        {
            let before_fields = before.rels().iter().map(relationship_bytes).sum::<usize>();
            let after_fields = after.rels().iter().map(relationship_bytes).sum::<usize>();
            observed = observed
                .saturating_add(before_fields)
                .saturating_add(after_fields)
                .saturating_add(relationship_image_bytes(before, &root)?)
                .saturating_add(relationship_image_bytes(after, &root)?);
        }

        observed =
            observed.saturating_add(ContentTypesChange::estimate(before, after, changes_types)?);
        Ok(RetainedEstimate {
            bytes: observed,
            changed_names,
        })
    }

    pub(crate) fn inverse(&self) -> Self {
        Self {
            deltas: self.deltas.iter().map(Delta::inverse).collect(),
            root: self
                .root
                .as_ref()
                .map(|(before, after)| (after.clone(), before.clone())),
            content_types: self.content_types.as_ref().map(ContentTypesChange::inverse),
        }
    }

    /// Attach the manifest views of both sides to a changed patch.
    fn with_manifests(mut self, before: &OpcPackage, after: &OpcPackage) -> Result<Self> {
        self.content_types = ContentTypesChange::between(before, after, &self.deltas)?;
        Ok(self)
    }

    /// Capture the parts named in `names` that differ between `before` and
    /// `after`.
    pub(crate) fn capture(
        before: &OpcPackage,
        after: &OpcPackage,
        names: &BTreeSet<String>,
    ) -> Result<Self> {
        let mut deltas = Vec::new();
        for name in names {
            let name = PackURI::new(name.as_str()).map_err(|error| invalid(error.to_string()))?;
            let before = before
                .get_part(&name)
                .ok()
                .map(|part| State::read(before, part, RelationshipPolicy::TrackSource))
                .transpose()?;
            let after = after
                .get_part(&name)
                .ok()
                .map(|part| State::read(after, part, RelationshipPolicy::TrackSource))
                .transpose()?;
            if before != after {
                deltas.push(Delta {
                    name,
                    before,
                    after,
                });
            }
        }
        Self {
            deltas,
            root: RelationshipState::root(before, after, RelationshipPolicy::TrackSource)?,
            content_types: None,
        }
        .with_manifests(before, after)
    }

    /// Capture every part that differs between `before` and `after`.
    ///
    /// The staged graph is a clone of the source, so an untouched part shares
    /// its payload allocation and compares by pointer; only changed parts are
    /// compared by value.
    pub(crate) fn capture_all(before: &OpcPackage, after: &OpcPackage) -> Result<Self> {
        // One commit changes at most as many parts as the package's source
        // limits admit.
        let maximum = before.read_limits().max_parts();
        let mut deltas = Vec::new();
        let mut push = |delta: Delta| -> Result<()> {
            if delta.before == delta.after {
                return Ok(());
            }
            if deltas.len() >= maximum {
                return Err(Error::limit(
                    crate::opc::LimitKind::Parts,
                    deltas.len() + 1,
                    maximum,
                ));
            }
            deltas.push(delta);
            Ok(())
        };
        for part in before.try_iter_parts() {
            let part = part?;
            let name = part.partname();
            match optional_part(after, name)? {
                Some(other) if same_part(before, part, after, other)? => {},
                other => push(Delta {
                    name: name.clone(),
                    before: Some(State::read(before, part, RelationshipPolicy::TrackSource)?),
                    after: other
                        .map(|part| State::read(after, part, RelationshipPolicy::TrackSource))
                        .transpose()?,
                })?,
            }
        }
        for part in after.try_iter_parts() {
            let part = part?;
            if optional_part(before, part.partname())?.is_none() {
                push(Delta {
                    name: part.partname().clone(),
                    before: None,
                    after: Some(State::read(after, part, RelationshipPolicy::TrackSource)?),
                })?;
            }
        }
        deltas.sort_unstable_by(|left, right| left.name.as_str().cmp(right.name.as_str()));
        Self {
            deltas,
            root: RelationshipState::root(before, after, RelationshipPolicy::TrackSource)?,
            content_types: None,
        }
        .with_manifests(before, after)
    }

    /// Replay onto `package`, refusing a package that is not the patch's
    /// before state.
    pub(crate) fn apply(&self, package: &Package, operation: &'static str) -> Result<Package> {
        if self.is_noop() {
            return Ok(package.clone());
        }
        package.workbook_ref().ensure_mutation_allowed(operation)?;
        let target = self.apply_graph(package.opc())?;
        package.derive(target)
    }

    /// Replay onto a copy of the OPC graph `source`, refusing a graph that is
    /// not the patch's before state; `source` is unchanged.
    pub(crate) fn apply_graph(&self, source: &OpcPackage) -> Result<OpcPackage> {
        if let Some((before, _)) = &self.root {
            if !before.matches_root(source)? {
                return Err(Error::PatchConflict {
                    part: "/_rels/.rels".to_owned(),
                });
            }
        }
        if let Some(change) = &self.content_types {
            change.check(source).map_err(content_types_error)?;
        }
        for delta in &self.deltas {
            delta.check(source).map_err(|error| match error {
                PatchError::Conflict => Error::PatchConflict {
                    part: delta.name.as_str().to_owned(),
                },
                PatchError::Opc(error) => Error::from(error),
            })?;
        }
        crate::signature_policy::ensure_unsigned(source)?;
        let mut target = source.clone();
        for delta in &self.deltas {
            delta.apply_to(&mut target)?;
        }
        if let Some((before, after)) = &self.root {
            before.apply_root(after, &mut target)?;
        }
        if let Some(change) = &self.content_types {
            change
                .apply_to(source, &mut target, RelationshipPolicy::TrackSource)
                .map_err(content_types_error)?;
        }
        Ok(target)
    }
}

mod staged;
#[cfg(test)]
mod tests;
mod worksheet;

pub(crate) use staged::Staged;
pub(crate) use worksheet::{WORKSHEET_CHILDREN, WorksheetLayout, core_edit_names, entity};

/// The `Patch`, `Commit` and `Diagnostics` types of one family, and its
/// `Error` re-export.
macro_rules! family {
    ($what:literal) => {
        pub use crate::Error;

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

            /// The semantic payload retained by this reversible patch.
            #[must_use]
            pub fn retained_bytes(&self) -> usize {
                self.0.retained_bytes()
            }
        }

        #[doc = concat!("What a committed ", $what, " edit changed.")]
        #[derive(Debug, Clone, Copy, PartialEq, Eq)]
        pub struct Diagnostics {
            parts: usize,
        }

        impl Diagnostics {
            /// Whether the edit changed the package.
            #[must_use]
            pub const fn changed(&self) -> bool {
                self.parts > 0
            }

            /// The number of package parts the edit added, changed or
            /// removed.
            #[must_use]
            pub const fn parts(&self) -> usize {
                self.parts
            }
        }

        #[doc = concat!("The result of a ", $what, " edit's `commit`.")]
        #[derive(Debug)]
        pub struct Commit {
            package: crate::Package,
            patch: Patch,
            diagnostics: Diagnostics,
        }

        impl Commit {
            pub(crate) fn new(
                (package, patch): (crate::Package, crate::part_edit::PartPatch),
            ) -> Self {
                let diagnostics = Diagnostics {
                    parts: patch.parts(),
                };
                Self {
                    package,
                    patch: Patch(patch),
                    diagnostics,
                }
            }

            /// The package after the edit.
            #[must_use]
            pub const fn package(&self) -> &crate::Package {
                &self.package
            }

            /// Consume the commit into the package after the edit.
            #[must_use]
            pub fn into_package(self) -> crate::Package {
                self.package
            }

            /// The exact, reversible patch.
            #[must_use]
            pub const fn patch(&self) -> &Patch {
                &self.patch
            }

            /// What the edit changed.
            #[must_use]
            pub const fn diagnostics(&self) -> &Diagnostics {
                &self.diagnostics
            }

            /// Consume the commit into the package and the patch.
            #[must_use]
            pub fn into_parts(self) -> (crate::Package, Patch) {
                (self.package, self.patch)
            }
        }
    };
}

pub(crate) use family;
