//! Direct ordinal removals and moves in an indexed paragraph-only body.

use litchi_core::Position;
use litchi_core::selector::Predicate;
use litchi_docx::document::{BodyAnchor, BodyBlock};

use super::append::{check_changed_policy, direct_body_edit};
use super::write::{Commit, WorkEdit};
use super::{Docx, structure};
use crate::{PathArg, Placement, Result};

pub(crate) struct Run {
    pub(crate) first: usize,
    base: Docx,
    edit: WorkEdit,
    count: usize,
    changed: bool,
    removals_only: bool,
    budget: usize,
}

pub(crate) fn ordinal(path: &PathArg<'_>) -> Option<Position> {
    let path = path.path();
    let [body, paragraph] = path.steps() else {
        return None;
    };
    let [Predicate::Index(position)] = paragraph.predicates() else {
        return None;
    };
    (path.is_absolute()
        && body.name() == "body"
        && body.predicates().is_empty()
        && paragraph.name() == "p")
        .then_some(*position)
}

impl Run {
    pub(crate) fn new(
        base: &Docx,
        path: &PathArg<'_>,
        budget: usize,
        first: usize,
    ) -> Result<Option<Self>> {
        base.owner().finish((|| {
            if base.signature() != crate::format::signature::Signature::Unsigned {
                return Ok(None);
            }
            base.edit_policy()?;
            structure::resolve_path(base, path)?;
            let (edit, removals_only) = match direct_body_edit(base, budget)? {
                Some(edit) => (edit, false),
                None => {
                    // Drawings often declare namespaces locally. Removing a
                    // paragraph only needs its ordinal, not a portable scope
                    // for insertion elsewhere. Reconcile all lost links once.
                    let edit = WorkEdit::from(base.edit_with_snapshot_budget(budget)?)?;
                    let source = match &edit {
                        WorkEdit::Eager(edit) => edit.source()?,
                        WorkEdit::Source(edit) => edit.source()?,
                    };
                    if source.table_count() != 0
                        || !base
                            .cached_body()
                            .is_some_and(|b| b.has_native_paragraph_positions(&source))
                        || memchr::memmem::find(source.xml_bytes(), b"drawing").is_none()
                    {
                        return Ok(None);
                    }
                    (edit, true)
                },
            };
            let count = match &edit {
                WorkEdit::Eager(edit) => edit.projected()?,
                WorkEdit::Source(edit) => edit.projected()?,
            }
            .paragraph_count();
            Ok(Some(Self {
                first,
                base: base.clone(),
                edit,
                count,
                changed: false,
                removals_only,
                budget,
            }))
        })())
    }

    /// A declined position or placement is resolved by the regular navigation
    /// path after publishing this run, preserving its path and error details.
    pub(crate) fn stage(
        &mut self,
        position: Position,
        to: Option<&Placement<'_>>,
    ) -> Result<Option<bool>> {
        self.base.owner().finish((|| {
            let slots = match &self.edit {
                WorkEdit::Eager(edit) => edit.remaining_operations(),
                WorkEdit::Source(edit) => edit.remaining_operations(),
            };
            if (self.removals_only && to.is_some())
                || position.get() >= self.count
                || slots < if to.is_some() { 2 } else { 1 }
            {
                return Ok(None);
            }
            let changed = if let Some(to) = to {
                let destination = match to {
                    Placement::Start => 0,
                    Placement::End => self.count - 1,
                    Placement::Position(at) if at.get() < self.count => at.get(),
                    _ => return Ok(None),
                };
                let anchor = if destination == self.count - 1 {
                    BodyAnchor::End
                } else {
                    BodyAnchor::Before(BodyBlock::Paragraph(Position::new(
                        destination + usize::from(position.get() <= destination),
                    )))
                };
                let before = match &self.edit {
                    WorkEdit::Eager(edit) => edit.projected()?,
                    WorkEdit::Source(edit) => edit.projected()?,
                };
                let moved = match &mut self.edit {
                    WorkEdit::Eager(edit) => edit.move_paragraph(position, anchor),
                    WorkEdit::Source(edit) => edit.move_paragraph(position, anchor),
                };
                match moved {
                    Ok(moved) if moved == position => false,
                    Ok(_) => {
                        let after = match &self.edit {
                            WorkEdit::Eager(edit) => edit.projected()?,
                            WorkEdit::Source(edit) => edit.projected()?,
                        };
                        before.xml_bytes() != after.xml_bytes()
                    },
                    Err(litchi_docx::document::Error::Refused {
                        reason: litchi_docx::document::Refusal::OpenRange,
                        ..
                    }) => return Ok(None),
                    Err(litchi_docx::document::Error::Limit {
                        kind: litchi_docx::document::LimitKind::ReplacementTextBytes,
                        ..
                    }) if self.changed => return Ok(None),
                    Err(error) => return Err(error.into()),
                }
            } else {
                // The individual edit can shorten a range or remove a comment.
                if let Err(error) = self.edit.remove_paragraph(position) {
                    if error.code() == crate::Code::UnsupportedCapability {
                        return Ok(None);
                    }
                    return Err(error);
                }
                self.count -= 1;
                true
            };
            if changed && !self.changed {
                check_changed_policy(&self.base)?;
                self.changed = true;
            }
            let (base, projected) = match &self.edit {
                WorkEdit::Eager(edit) => (edit.source()?, edit.projected()?),
                WorkEdit::Source(edit) => (edit.source()?, edit.projected()?),
            };
            let observed = base
                .xml_bytes()
                .len()
                .saturating_add(projected.xml_bytes().len());
            if observed > self.budget {
                return Err(litchi_docx::document::Error::Limit {
                    kind: litchi_docx::document::LimitKind::ProjectedXmlBytes,
                    observed,
                    maximum: self.budget,
                }
                .into());
            }
            Ok(Some(changed))
        })())
    }
    pub(crate) fn commit(self) -> Result<(Docx, Commit)> {
        let commit = self.base.owner().finish(self.edit.commit(&self.base))?;
        Ok((self.base, commit))
    }
}
