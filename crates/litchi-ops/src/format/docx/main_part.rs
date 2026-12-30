//! Publish an immutable main-part edit prepared by a focused leaf codec.

use super::{
    Docx, DocxEditor, DocxOwner,
    write::{Commit, WorkEdit},
};
use crate::{
    Result,
    transaction::{Error, LimitKind},
};
use std::sync::Arc;

/// All focused edits with known ranges pass through this splice. The
/// revision editor can instead return a fully reconstructed document.
pub(super) fn splice(
    xml: &[u8],
    replacements: Vec<(std::ops::Range<usize>, Vec<u8>)>,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    let mut check = litchi_docx::document::BlockReadback::default();
    for (range, new) in &replacements {
        if let Some(old) = xml.get(range.clone()) {
            check.record(old, new);
        }
    }
    let after = super::review::splice(xml, replacements, budget)?;
    check.validate(&after)?;
    Ok(after)
}

impl Docx {
    pub(super) fn change_main(
        &self,
        editor: DocxEditor,
        budget: usize,
        operations: usize,
        change: impl FnOnce(
            &Arc<Vec<u8>>,
            &litchi_docx::SemanticLimits,
            &litchi_docx::document::Snapshot,
            &WorkEdit,
        ) -> Result<Arc<Vec<u8>>>,
    ) -> Result<Commit> {
        self.publish_main(editor, budget, operations, false, change)
    }

    pub(super) fn publish_main(
        &self,
        editor: DocxEditor,
        budget: usize,
        operations: usize,
        review: bool,
        change: impl FnOnce(
            &Arc<Vec<u8>>,
            &litchi_docx::SemanticLimits,
            &litchi_docx::document::Snapshot,
            &WorkEdit,
        ) -> Result<Arc<Vec<u8>>>,
    ) -> Result<Commit> {
        let edit = WorkEdit::from(editor)?;
        let source = match &edit {
            WorkEdit::Source(edit) => edit.source()?,
            WorkEdit::Eager(edit) => edit.source()?,
        };
        let before = source.shared_xml()?;
        let limits = match self.owner() {
            DocxOwner::Source(p) => p.semantic_limits(),
            DocxOwner::Eager(p) => p.semantic_limits(),
        };
        if review {
            match self.owner() {
                DocxOwner::Source(p) => p.check_revision_review_policy()?,
                DocxOwner::Eager(p) => p.check_revision_review_policy()?,
            }
        }
        let after = change(&before, limits, &source, &edit)?;
        if before == after {
            return edit.commit(self);
        }
        self.edit_policy()?;
        let observed = before.len().saturating_add(after.len());
        if observed > budget {
            return Err(Error::Limit {
                kind: LimitKind::SnapshotBytes,
                observed,
                maximum: budget,
            }
            .into());
        }
        if review {
            source.validate_replacement(&after)?;
        }
        let next = match self.owner() {
            DocxOwner::Source(package)
                if self.signature() != crate::format::signature::Signature::RemovalAuthorized =>
            {
                if !review {
                    package.check_document_edit_policy()?;
                }
                let graph = package.document_topology()?;
                let main = graph.main_document_part()?.partname().clone();
                let changed = graph.apply_xml_bytes(&main, &before, Arc::clone(&after))?;
                self.adopt_source_package(package.with_prepared_topology(changed)?)?
            },
            owner => {
                let package =
                    if self.signature() == crate::format::signature::Signature::RemovalAuthorized {
                        self.unsigned_package()?
                    } else if let DocxOwner::Eager(package) = owner {
                        package.clone()
                    } else {
                        return Err(super::element::refusal(
                            "the main-document editor requires its own package",
                        ));
                    };
                if !review {
                    package.check_document_edit_policy()?;
                }
                let mut edit = package.edit_opc();
                let main = edit.package().main_document_part()?.partname().clone();
                edit.package_mut()
                    .get_part_mut(&main)?
                    .set_blob_shared(Arc::clone(&after));
                self.adopt_eager_package(edit.commit()?.into_package())
            },
        };
        // Only materialize a package editor if review discarded an object
        // or note reference. A pending deletion still owns its content.
        if review
            && [
                b"drawing".as_slice(),
                b"imagedata",
                b"object",
                b"footnoteReference",
                b"endnoteReference",
            ]
            .iter()
            .any(|tag| {
                memchr::memmem::find_iter(&before, tag).count()
                    > memchr::memmem::find_iter(&after, tag).count()
            })
        {
            let mut edit =
                WorkEdit::from(next.eager_editor(next.edit_with_snapshot_budget(budget)?)?)?;
            if let WorkEdit::Eager(editor) = &mut edit {
                editor.release_reviewed_content(&before)?;
            }
            let parts = edit.commit(&next)?;
            return Ok(Commit::from_main(next, before, after, operations).with_parts(parts));
        }
        Ok(Commit::from_main(next, before, after, operations))
    }
}
