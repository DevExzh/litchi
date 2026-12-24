//! Map graph checks and validation callbacks to the document error type.

use litchi_opc::patch::{GraphPatch as Graph, PatchError};
use litchi_opc::{OpcPackage, PackURI, Relationships};

use crate::error::{Error, Result};

#[derive(Clone, Default, PartialEq)]
pub(crate) struct GraphPatch(Graph);

impl GraphPatch {
    pub(crate) fn between(base: &OpcPackage, next: &OpcPackage) -> Result<Self> {
        Ok(Self(Graph::between(base, next)?))
    }

    pub(crate) fn is_noop(&self) -> bool {
        self.0.is_noop()
    }

    pub(crate) fn inverse(&self) -> Self {
        Self(self.0.inverse())
    }

    pub(crate) fn check(&self, package: &OpcPackage, operation: &'static str) -> Result<()> {
        self.0.check(package).map_err(|error| match error {
            PatchError::Conflict => Error::conflict(
                operation,
                "the package does not hold the patch's before state",
            ),
            PatchError::Opc(error) => Error::from(error),
        })
    }

    pub(crate) fn apply_to(&self, package: &mut OpcPackage) -> Result<()> {
        Ok(self.0.apply_to(package)?)
    }

    pub(crate) fn for_each_part_delta(
        &self,
        visit: impl FnMut(
            &PackURI,
            Option<(&str, &[u8], &Relationships)>,
            Option<(&str, &[u8], &Relationships)>,
        ) -> Result<()>,
    ) -> Result<()> {
        self.0.for_each_part_delta(visit)
    }

    pub(crate) fn validate_after_relationships(
        &self,
        validate: impl FnMut(Option<&PackURI>, &Relationships) -> Result<()>,
    ) -> Result<()> {
        self.0.validate_after_relationships(validate)
    }
}

impl std::fmt::Debug for GraphPatch {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        self.0.fmt(f)
    }
}
