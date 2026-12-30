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
        self.publish_stories(
            editor,
            budget,
            operations,
            review,
            |before, limits, source, edit| Ok((change(before, limits, source, edit)?, Vec::new())),
        )
    }

    pub(super) fn publish_stories(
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
        ) -> Result<(Arc<Vec<u8>>, Vec<StoryEdit>)>,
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
            self.check_review_policy()?;
        }
        let (after, stories) = change(&before, limits, &source, &edit)?;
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
        } else if !stories.is_empty() {
            self.check_review_policy()?;
        }
        self.publish_parts(
            (before, after),
            operations,
            review || !stories.is_empty(),
            stories,
            budget,
            Some(&source),
        )
    }

    fn check_review_policy(&self) -> Result<()> {
        super::parts::source_or(
            self,
            |p| p.check_revision_review_policy(),
            |p| p.check_revision_review_policy(),
        )
    }

    /// Native main-story edits usually publish their own result directly.
    /// Reconcile only edits that can discard an anchor. A native graph
    /// operation already maintains its own relationships and resources.
    pub(super) fn release_removed_content(
        &self,
        candidate: &Docx,
        patch: &litchi_docx::document::Patch,
        operations: usize,
        budget: Option<usize>,
    ) -> Result<Option<Commit>> {
        use litchi_docx::document::Operation;
        let mut check = false;
        for op in patch.operations() {
            match op {
                Operation::ChangeGraph { .. }
                | Operation::InsertTransferredParagraph { .. }
                | Operation::RemoveTransferredParagraph { .. } => return Ok(None),
                Operation::RemoveParagraphFragment { xml, .. }
                | Operation::RemoveElement { xml, .. }
                | Operation::RemoveRun { xml, .. } => check |= released(xml, &[]),
                Operation::ReplaceElement { before, after, .. } => check |= released(before, after),
                // Direct text-slot edits retain non-text run children.
                Operation::ReplaceCellText { .. } | Operation::ReplaceCellParagraphText { .. } => {
                    check = true
                },
                _ => {},
            }
        }
        if !check || !released(patch.source().xml_bytes(), patch.target().xml_bytes()) {
            return Ok(None);
        }
        // The native edit has already published and validated the XML.
        if let DocxOwner::Source(package) = candidate.owner()
            && let Some(cleaned) = patch
                .source()
                .try_release_main(&package.document_topology()?)
        {
            let next = candidate.adopt_source_package(package.with_prepared_topology(cleaned)?)?;
            return Ok(Some(Commit::from_main(
                next,
                patch.source().shared_xml()?,
                patch.target().shared_xml()?,
                operations,
            )));
        }
        self.publish_parts(
            (patch.source().shared_xml()?, patch.target().shared_xml()?),
            operations,
            false,
            Vec::new(),
            budget.unwrap_or(usize::MAX),
            None,
        )
        .map(Some)
    }

    // Keep the OPC graph publication shared across the different edit closures.
    #[inline(never)]
    fn publish_parts(
        &self,
        (before, after): (Arc<Vec<u8>>, Arc<Vec<u8>>),
        operations: usize,
        review: bool,
        stories: Vec<StoryEdit>,
        budget: usize,
        pending: Option<&litchi_docx::document::Snapshot>,
    ) -> Result<Commit> {
        // Pending deletions still own their content. Promote a source
        // only when an edit actually discards an object or note reference.
        let released_stories: Vec<_> = stories
            .iter()
            .filter(|part| released(&part.before, &part.after))
            .map(|part| &part.name)
            .collect();
        // Native removals have already established the loss and tried
        // their committed XML. Only a pending edit needs that work here.
        let release =
            pending.is_none() || !released_stories.is_empty() || released(&before, &after);
        if release
            && stories.is_empty()
            && let Some(source) = pending
            && let DocxOwner::Source(package) = self.owner()
            && self.signature() != crate::format::signature::Signature::RemovalAuthorized
        {
            if !review {
                package.check_document_edit_policy()?;
            }
            let graph = package.document_topology()?;
            let main = graph.main_document_part()?;
            if let Ok(changed) = graph.apply_xml_bytes(main.partname(), &before, after.clone())
                && let Some(cleaned) = source.try_release_main(&changed)
            {
                let next = self.adopt_source_package(package.with_prepared_topology(cleaned)?)?;
                return Ok(Commit::from_main(next, before, after, operations));
            }
        }
        let mut cleanup = None;
        let next = match self.owner() {
            DocxOwner::Source(package)
                if !release
                    && self.signature()
                        != crate::format::signature::Signature::RemovalAuthorized =>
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
                    } else {
                        match owner {
                            DocxOwner::Eager(package) => package.clone(),
                            DocxOwner::Source(source) => self.promoted(source)?,
                        }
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
                if release {
                    let options =
                        litchi_docx::document::EditOptions::default().max_snapshot_bytes(budget);
                    let commit = edit.commit_review(&released_stories, options)?;
                    let diagnostics = commit.diagnostics();
                    let (package, patch) = commit.into_parts();
                    let file = self.adopt_eager_package(package);
                    cleanup = Some(Commit::from_parts(file.clone(), patch, diagnostics));
                    file
                } else {
                    self.adopt_eager_package(edit.commit()?.into_package())
                }
            },
        };
        let commit = Commit::from_main(next, before, after, operations).with_stories(stories);
        Ok(match cleanup {
            Some(parts) => commit.with_parts(parts),
            None => commit,
        })
    }
}

fn released(before: &[u8], after: &[u8]) -> bool {
    fn count(xml: &[u8], tag: &[u8]) -> usize {
        memchr::memmem::find_iter(xml, tag)
            .filter(|&at| {
                at > 0
                    && matches!(xml[at - 1], b':' | b'<')
                    && xml
                        .get(at + tag.len())
                        .is_some_and(|c| c.is_ascii_whitespace() || matches!(c, b'/' | b'>'))
            })
            .count()
    }
    [
        b"drawing".as_slice(),
        b"imagedata",
        b"object",
        b"headerReference",
        b"footerReference",
        b"footnoteReference",
        b"endnoteReference",
    ]
    .iter()
    .any(|tag| {
        let existing = count(before, tag);
        existing > 0 && existing > count(after, tag)
    })
}
