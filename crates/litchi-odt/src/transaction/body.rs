//! Stage body and style operations for a single publication.
use super::{
    CoreResult, Edit, FamilyResult, LimitKind, MAX_BODY_OPERATIONS, Operation, PackageError,
    SemanticLimitKind,
};

impl Edit {
    /// Stage one structural body edit against the source's body index.
    pub(super) fn stage_body(
        &mut self,
        stage: impl FnOnce(&mut crate::body::BodyEdits, crate::body::Body<'_>) -> CoreResult<()>,
    ) -> FamilyResult<&mut Self> {
        let document = self.body_source()?;
        let body = document.body()?;
        let edits = self.body.get_or_insert_with(Box::default);
        stage(edits, body)?;
        self.record_body_edit()
    }

    // Keep admission and accounting shared across the body and style callbacks.
    #[inline(never)]
    fn body_source(&self) -> FamilyResult<crate::Document> {
        let staged = match self.operations.as_slice() {
            [] => 0,
            [Operation::Body { count }]
                if !self.body.as_ref().is_some_and(|edits| edits.named_style) =>
            {
                *count
            },
            _ => {
                return Err(PackageError::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "odt.edit.stage_body",
                    "body edits must precede other staged operations",
                ));
            },
        };
        if staged >= MAX_BODY_OPERATIONS {
            return Err(PackageError::Limit {
                kind: LimitKind::Semantic(SemanticLimitKind::Edits),
                observed: staged.saturating_add(1) as u64,
                maximum: MAX_BODY_OPERATIONS as u64,
            });
        }
        self.source.document()
    }

    #[inline(never)]
    fn record_body_edit(&mut self) -> FamilyResult<&mut Self> {
        match self.operations.first_mut() {
            Some(Operation::Body { count }) => {
                *count += 1;
                Ok(self)
            },
            _ => self.push(Operation::Body { count: 1 }),
        }
    }
}
