//! Staging and publication of presentation edits.

use super::{Arc, OpcPackage, Package, PartPatch, Result};

/// A staged part-level edit of one [`Package`].
#[derive(Debug)]
pub(crate) struct Staged<'a> {
    package: &'a Package,
    source: &'a OpcPackage,
    staged: Option<OpcPackage>,
    changed: bool,
}

impl<'a> Staged<'a> {
    /// Start staging; refuses a package whose typed mutations are not allowed
    /// (a package with retained encryption provenance).
    pub(crate) fn new(package: &'a Package, operation: &'static str) -> Result<Self> {
        package.ensure_plain_mutation(operation)?;
        Ok(Self {
            package,
            source: &package.opc,
            staged: None,
            changed: false,
        })
    }

    /// Start staging a raw graph edit, which the encryption policy does not
    /// refuse: the raw OPC family declassifies its result instead.
    pub(crate) fn raw(package: &'a Package) -> Self {
        Self {
            package,
            source: &package.opc,
            staged: None,
            changed: false,
        }
    }

    /// The staged OPC graph.
    pub(crate) const fn opc(&self) -> &OpcPackage {
        match &self.staged {
            Some(staged) => staged,
            None => self.source,
        }
    }

    /// The semantic laser policy retained by the owning package.
    pub(crate) fn laser_limits(&self) -> crate::laser::Limits {
        self.package.semantic_limits().laser()
    }

    /// The semantic shape policy retained by the owning package.
    pub(crate) fn shape_limits(&self) -> crate::shape::Limits {
        self.package.semantic_limits().shape()
    }

    /// The owner-retained semantic codec policies for this staged family.
    pub(crate) fn semantic_limits(&self) -> crate::open_options::SemanticLimits {
        self.package.semantic_limits()
    }

    pub(crate) fn changes_limits(
        &self,
    ) -> crate::presentation_properties::metadata::changes::Limits {
        self.package.semantic_limits().changes()
    }

    pub(crate) fn revision_limits(
        &self,
    ) -> crate::presentation_properties::metadata::revision::Limits {
        self.package.semantic_limits().revision()
    }

    pub(crate) fn slide_sync_limits(
        &self,
    ) -> crate::presentation_properties::metadata::slide_sync::Limits {
        self.package.semantic_limits().slide_sync()
    }

    pub(crate) fn tracks_limits(&self) -> crate::presentation_properties::metadata::tracks::Limits {
        self.package.semantic_limits().tracks()
    }

    pub(crate) fn events_limits(&self) -> crate::presentation_properties::metadata::events::Limits {
        self.package.semantic_limits().events()
    }

    /// Run one typed graph operation on the staged graph. An error leaves
    /// the staged graph as it was before the operation.
    pub(crate) fn update<T>(
        &mut self,
        operation: impl FnOnce(&mut OpcPackage) -> Result<T>,
    ) -> Result<T> {
        let mut candidate = self.opc().clone();
        let value = operation(&mut candidate)?;
        self.staged = Some(candidate);
        self.changed = true;
        Ok(value)
    }

    /// Discard every staged change.
    pub(crate) fn reset(&mut self) {
        self.staged = None;
        self.changed = false;
    }

    /// Capture the patch and publish the staged package; an unchanged
    /// staging publishes the source package.
    pub(crate) fn commit(self) -> Result<(Package, PartPatch)> {
        if !self.changed {
            let mut patch = PartPatch::default();
            patch.bind_noop_identity(self.package)?;
            return Ok((self.package.duplicate(), patch));
        }
        let Some(staged) = self.staged else {
            let mut patch = PartPatch::default();
            patch.bind_noop_identity(self.package)?;
            return Ok((self.package.duplicate(), patch));
        };
        let staged = Arc::new(staged);
        let mut patch = PartPatch::capture(&self.package.opc, &staged)?;
        if patch.is_noop() {
            patch.bind_noop_identity(self.package)?;
            return Ok((self.package.duplicate(), patch));
        }
        let replay_index = patch.replay_index_after(self.package, &staged)?;
        Ok((
            self.package.derive_with_part_bytes_and_replay_index(
                staged,
                patch.part_bytes_after,
                replay_index,
            ),
            patch,
        ))
    }
}
