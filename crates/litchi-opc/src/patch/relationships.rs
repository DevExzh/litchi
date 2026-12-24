//! Captured relationships and their XML publication state.

use std::sync::Arc;

use crate::{OpcPackage, PackURI, Relationships, Result, TargetMode};

/// How a reversible change handles the XML of publication manifests.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PublicationPolicy {
    /// Compare and restore exact published bytes regardless of provenance.
    Published,
    /// Preserve the distinction between retained XML and authored output.
    TrackSource,
    /// Leave authored XML lazy and restore manifests after all typed changes.
    Deferred,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct Relationship {
    id: String,
    kind: String,
    target: String,
    mode: TargetMode,
}

fn relationships(graph: &Relationships) -> Vec<Relationship> {
    let mut states: Vec<_> = graph
        .iter()
        .map(|relationship| Relationship {
            id: relationship.r_id().to_owned(),
            kind: relationship.reltype().to_owned(),
            target: relationship.target_ref().to_owned(),
            mode: relationship.target_mode(),
        })
        .collect();
    states.sort_unstable_by(|left, right| left.id.cmp(&right.id));
    states
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum Image {
    Published(Arc<Vec<u8>>),
    Retained(Arc<Vec<u8>>),
    Authored(Arc<Vec<u8>>),
    Deferred(Option<Arc<Vec<u8>>>),
}

impl Image {
    fn read(
        package: &OpcPackage,
        owner: &PackURI,
        graph: &Relationships,
        policy: PublicationPolicy,
    ) -> Result<(Self, bool)> {
        let retained = package.retained_relationships_xml(owner)?;
        let present = retained.as_ref().map_or_else(
            || owner.as_str() == "/" || !graph.is_empty(),
            |(_, present)| *present,
        );
        if policy == PublicationPolicy::Deferred {
            return Ok((Self::Deferred(retained.map(|(xml, _)| xml)), present));
        }
        let source = retained.is_some();
        let bytes = match retained {
            Some((bytes, _)) => bytes,
            None => package.authored_relationships_xml(owner, package.read_limits())?,
        };
        let image = if policy == PublicationPolicy::Published {
            Self::Published(bytes)
        } else if source {
            Self::Retained(bytes)
        } else {
            Self::Authored(bytes)
        };
        Ok((image, present))
    }

    fn policy(&self) -> PublicationPolicy {
        match self {
            Self::Published(_) => PublicationPolicy::Published,
            Self::Retained(_) | Self::Authored(_) => PublicationPolicy::TrackSource,
            Self::Deferred(_) => PublicationPolicy::Deferred,
        }
    }

    fn bytes(&self) -> Option<&Arc<Vec<u8>>> {
        match self {
            Self::Published(bytes) | Self::Retained(bytes) | Self::Authored(bytes) => Some(bytes),
            Self::Deferred(bytes) => bytes.as_ref(),
        }
    }
}

/// One owner's typed edges and relationship member, independent of unrelated parts.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RelationshipState {
    entries: Vec<Relationship>,
    image: Image,
    member_present: bool,
}

impl RelationshipState {
    /// Capture a relationship set without materializing authored XML.
    ///
    /// # Errors
    /// Returns a source error if the retained relationship member cannot be read.
    pub fn read(package: &OpcPackage, owner: &PackURI, graph: &Relationships) -> Result<Self> {
        Self::capture(package, owner, graph, PublicationPolicy::Deferred)
    }

    pub(super) fn capture(
        package: &OpcPackage,
        owner: &PackURI,
        graph: &Relationships,
        policy: PublicationPolicy,
    ) -> Result<Self> {
        let (image, member_present) = Image::read(package, owner, graph, policy)?;
        let entries = if owner.as_str() == "/" && policy == PublicationPolicy::Published {
            // Replay replaces the whole root member from its exact image.
            Vec::new()
        } else {
            relationships(graph)
        };
        Ok(Self {
            entries,
            image,
            member_present,
        })
    }

    /// Capture both endpoints when the package relationships changed.
    ///
    /// # Errors
    /// Returns a package error if the relationship member cannot be read or authored.
    pub fn root(
        before: &OpcPackage,
        after: &OpcPackage,
        policy: PublicationPolicy,
    ) -> Result<Option<(Self, Self)>> {
        let owner = PackURI::new("/")?;
        let same_entries = before.rels().same_entries(after.rels());
        if same_entries && before.same_retained_relationships(after, &owner)? {
            return Ok(None);
        }
        let pair = (
            Self::capture(before, &owner, before.rels(), policy)?,
            Self::capture(after, &owner, after.rels(), policy)?,
        );
        Ok(
            (policy == PublicationPolicy::Deferred || !same_entries || pair.0 != pair.1)
                .then_some(pair),
        )
    }

    /// XML retained by this endpoint, including eager canonical output.
    pub fn xml(&self) -> Option<&Arc<Vec<u8>>> {
        self.image.bytes()
    }

    /// Whether the relationship member is present, even if it has no edges.
    #[must_use]
    pub fn member_present(&self) -> bool {
        self.member_present
    }

    /// Logical string bytes in the captured relationship entries.
    pub fn entry_bytes(&self) -> usize {
        self.entries.iter().fold(0usize, |total, entry| {
            total
                .saturating_add(entry.id.len())
                .saturating_add(entry.kind.len())
                .saturating_add(entry.target.len())
        })
    }

    /// Whether the package still holds this root relationship state.
    ///
    /// # Errors
    /// Returns a package error if the current relationship member cannot be read.
    pub fn matches_root(&self, package: &OpcPackage) -> Result<bool> {
        self.matches(package, &PackURI::new("/")?, package.rels())
    }

    fn matches_entries(&self, graph: &Relationships) -> bool {
        graph.len() == self.entries.len()
            && self.entries.iter().all(|state| {
                graph.get(&state.id).is_some_and(|candidate| {
                    candidate.reltype() == state.kind
                        && candidate.target_ref() == state.target
                        && candidate.target_mode() == state.mode
                })
            })
    }

    pub(super) fn matches(
        &self,
        package: &OpcPackage,
        owner: &PackURI,
        graph: &Relationships,
    ) -> Result<bool> {
        let root = owner.as_str() == "/";
        let image_only = root && matches!(self.image, Image::Published(_));
        if !image_only && !self.matches_entries(graph) {
            return Ok(false);
        }
        // An authored root is replayed by rebuilding its typed edges.
        if root && matches!(self.image, Image::Authored(_)) {
            return Ok(true);
        }
        let (current, present) = Image::read(package, owner, graph, self.image.policy())?;
        if self.member_present != present {
            return Ok(false);
        }
        match (&self.image, &current) {
            (Image::Deferred(_), _) if !present => Ok(true),
            (Image::Deferred(None), Image::Deferred(Some(bytes)))
            | (Image::Deferred(Some(bytes)), Image::Deferred(None)) => {
                let authored = package.authored_relationships_xml(owner, package.read_limits())?;
                Ok(authored.as_slice() == bytes.as_slice())
            },
            (Image::Authored(expected), Image::Retained(actual)) => Ok(expected == actual),
            (expected, current) => Ok(expected == current),
        }
    }

    pub(super) fn add_relationships(&self, graph: &mut Relationships) -> Result<()> {
        for relationship in &self.entries {
            graph.try_add_relationship(
                relationship.kind.clone(),
                relationship.target.clone(),
                relationship.id.clone(),
                relationship.mode,
            )?;
        }
        Ok(())
    }

    fn replace(
        &self,
        target: &mut OpcPackage,
        owner: &PackURI,
        bytes: &Arc<Vec<u8>>,
    ) -> Result<()> {
        let limits = target.read_limits();
        let current = target.source_relationships(owner, limits)?;
        target.try_replace_relationships_bytes(
            &current,
            Arc::clone(bytes),
            self.member_present,
            limits,
        )?;
        Ok(())
    }

    pub(super) fn restore_part(&self, target: &mut OpcPackage, owner: &PackURI) -> Result<()> {
        if matches!(self.image, Image::Deferred(_)) {
            return Ok(());
        }
        let (current, present) = Image::read(
            target,
            owner,
            target.get_part(owner)?.rels(),
            self.image.policy(),
        )?;
        if let Image::Published(bytes) | Image::Retained(bytes) = &self.image
            && (self.image != current || self.member_present != present)
        {
            self.replace(target, owner, bytes)?;
        }
        Ok(())
    }

    /// Install root XML directly when source binding matters. Otherwise
    /// rebuild the typed edges before any deferred manifest restoration.
    ///
    /// # Errors
    /// Returns a package error if the replacement cannot be installed.
    pub fn apply_root(&self, after: &Self, target: &mut OpcPackage) -> Result<()> {
        if let Image::Published(bytes) | Image::Retained(bytes) = &after.image {
            return after.replace(target, &PackURI::new("/")?, bytes);
        }
        let graph = target.rels_mut();
        for relationship in &self.entries {
            graph.remove(&relationship.id);
        }
        after.add_relationships(graph)
    }

    pub(super) fn payload_only(&self, other: &Self) -> bool {
        if matches!(self.image, Image::Deferred(_)) {
            self == other
        } else {
            self.member_present == other.member_present && self.image == other.image
        }
    }
}
