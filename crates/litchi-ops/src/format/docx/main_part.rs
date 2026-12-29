//! Publish an immutable main-part edit prepared by a focused leaf codec.

use super::{
    Docx, DocxEditor, DocxOwner,
    review::stories::StoryEdit,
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
        self.publish_stories(editor, budget, operations, review.then(Vec::new), change)
    }

    pub(super) fn publish_stories(
        &self,
        editor: DocxEditor,
        budget: usize,
        operations: usize,
        stories: Option<Vec<StoryEdit>>,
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
        let review = stories.is_some();
        let stories = stories.unwrap_or_default();
        if review {
            match self.owner() {
                DocxOwner::Source(p) => p.check_revision_review_policy()?,
                DocxOwner::Eager(p) => p.check_revision_review_policy()?,
            }
        }
        let after = change(&before, limits, &source, &edit)?;
        if before == after && stories.is_empty() {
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
                let mut changed = if before == after {
                    graph
                } else {
                    graph.apply_xml_bytes(&main, &before, Arc::clone(&after))?
                };
                for part in &stories {
                    changed =
                        changed.apply_xml_bytes(&part.name, &part.before, part.after.clone())?;
                }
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
                if before != after {
                    edit.package_mut()
                        .get_part_mut(&main)?
                        .set_blob_shared(Arc::clone(&after));
                }
                for part in &stories {
                    edit.package_mut()
                        .get_part_mut(&part.name)?
                        .set_blob_shared(part.after.clone());
                }
                self.adopt_eager_package(edit.commit()?.into_package())
            },
        };
        Ok(Commit::from_main(next, before, after, operations).with_stories(stories))
    }
}
