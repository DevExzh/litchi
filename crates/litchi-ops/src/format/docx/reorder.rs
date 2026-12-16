//! Direct ordinal removals and moves in an indexed body.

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
    has_tables: bool,
    changed: bool,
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
            let Some(edit) = direct_body_edit(base, budget)? else {
                return Ok(None);
            };
            let projected = match &edit {
                WorkEdit::Eager(edit) => edit.projected()?,
                WorkEdit::Source(edit) => edit.projected()?,
            };
            Ok(Some(Self {
                first,
                base: base.clone(),
                edit,
                count: projected.paragraph_count(),
                has_tables: projected.table_count() != 0,
                changed: false,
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
            if position.get() >= self.count || slots < if to.is_some() { 2 } else { 1 } {
                return Ok(None);
            }
            let changed = if let Some(to) = to {
                // A move addresses a body child, which may be a table.
                // Only removals use the paragraph axis exclusively.
                if self.has_tables {
                    return Ok(None);
                }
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
                    Err(litchi_docx::document::Error::Limit {
                        kind: litchi_docx::document::LimitKind::ReplacementTextBytes,
                        ..
                    }) if self.changed => return Ok(None),
                    Err(error) => return Err(error.into()),
                }
            } else {
                self.edit.remove_paragraph(position)?;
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
