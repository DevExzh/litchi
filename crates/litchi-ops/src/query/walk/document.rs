//! An explicit RTF document selector can match the root itself.

use super::{Ancestors, ElementKind, Found, Inspect, Result, ScopePlan, Verdict, Walk, bit};

impl<'f, N: Inspect<'f>> Walk<'_, 'f, N>
where
    N::Node: Clone,
{
    /// Wildcards, scoped searches and the fast descendant walk still start
    /// at the children. The adapter marks the root as explicit-only.
    pub(super) fn selects_document(&self) -> bool {
        matches!(N::FORMAT, litchi_core::FileFormat::Rtf)
            && matches!(self.plan.scope, ScopePlan::Root)
            && self.plan.wanted & bit(N::Kind::ROOT) != 0
    }

    pub(super) fn visit_document(&mut self) -> Result<Option<Found<'f, N>>> {
        let kind = N::Kind::ROOT;
        let root = self.state.frames[0].node.clone();
        self.engine().charge_visit()?;
        // The root is unique, so even [last()] is final here.
        if matches!(self.engine().visit(&root, kind, 0, 0)?, Verdict::No) {
            return Ok(None);
        }
        self.state.yielded += 1;
        self.state.out = Some(root);
        Ok(Some(Found {
            kind,
            ordinal: 0,
            ancestors: Ancestors::Frames(0),
        }))
    }
}
