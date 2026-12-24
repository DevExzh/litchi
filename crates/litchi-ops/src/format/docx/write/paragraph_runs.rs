//! Paragraph-wide character formatting and direct-body selector edits.

use super::{
    Assignment, Code, Error, Operation, Result, Selection, Target, WorkEdit, WriteSelection,
    property_error,
};
use litchi_docx::document::{ElementPath, ElementStep};

// Text may create runs. Apply explicit paragraph-mark overrides after the
// character assignments, so they never cause an absent mark to be mirrored.
pub(super) fn order(assignments: &mut [Assignment<'_>]) -> Result<()> {
    if assignments.len() < 2 || !assignments.iter().any(|a| a.setter().paragraph_run()) {
        return Ok(());
    }
    for (i, a) in assignments.iter().enumerate() {
        if a.setter().paragraph_run() && assignments[..i].iter().any(|b| b.setter() == a.setter()) {
            return Err(property_error(
                Error::new(
                    Code::InvalidArgument,
                    "repeated paragraph formatting property",
                ),
                &a.key,
            ));
        }
    }
    assignments.sort_by_key(|a| {
        if a.setter().is_text() {
            0
        } else if a.setter().paragraph_run() {
            1
        } else {
            2
        }
    });
    Ok(())
}

pub(super) fn refused(error: Error, assignment: &Assignment<'_>) -> Error {
    let error = match error.code() {
        Code::UnsupportedCapability | Code::UnsupportedType => {
            error.caused_by_argument(Code::UnsupportedProperty)
        },
        _ => error,
    };
    property_error(error, &assignment.key)
}

impl WorkEdit {
    pub(super) fn bulk_paragraph_runs(
        &mut self,
        targets: &[Target],
        assignments: &[Assignment<'_>],
    ) -> Result<bool> {
        if targets.len() < 2
            || targets[0].kind != super::TargetKind::Paragraph
            || !assignments.iter().any(|a| a.setter().paragraph_run())
        {
            return Ok(false);
        }
        let mut positions = Vec::with_capacity(targets.len());
        for target in targets {
            let Selection::Body(WriteSelection::Paragraph(position)) = target.selection else {
                return Ok(false);
            };
            positions.push(position);
        }
        let assignments = if assignments[0].setter().is_text() {
            if !self.bulk_paragraph_text(targets, &assignments[..1])? {
                return Ok(false);
            }
            &assignments[1..]
        } else {
            assignments
        };
        let (characters, paragraphs) =
            assignments.split_at(assignments.partition_point(|a| a.setter().paragraph_run()));
        let failure = std::cell::Cell::new(None);
        let mut apply_paragraph = |p: &mut litchi_docx::properties::Paragraph| {
            for a in paragraphs {
                if let Err(error) = a.entry.prepare(Operation::Set, &a.value, |setter, value| {
                    setter.apply_paragraph(p, value)
                }) {
                    failure.set(Some(property_error(error, &a.key)));
                }
            }
        };
        let mut apply = |run: &mut litchi_docx::properties::Run| {
            for a in characters {
                if let Err(error) = a.entry.prepare(Operation::Set, &a.value, |setter, value| {
                    setter.apply_run(run, value)
                }) {
                    failure.set(Some(property_error(error, &a.key)));
                }
            }
        };
        both!(self, |edit| edit
            .format_body_paragraph_runs(&positions, &mut apply_paragraph, &mut apply)
            .map(|_| ()))
        .map_err(|e| refused(e.into(), &assignments[0]))?;
        failure.into_inner().map_or(Ok(true), Err)
    }

    pub(super) fn paragraph_runs(
        &mut self,
        target: &Target,
        assignment: &Assignment<'_>,
    ) -> Result<()> {
        let body;
        let path = match &target.selection {
            Selection::Body(WriteSelection::Paragraph(position)) => {
                body = ElementPath::new([ElementStep::Paragraph(*position)]);
                &body
            },
            Selection::Element(path) => path,
            _ => {
                return Err(super::element::refusal(
                    "a paragraph font needs a paragraph target",
                ));
            },
        };
        assignment
            .entry
            .prepare(Operation::Set, &assignment.value, |setter, value| {
                let mut failure = None;
                both!(self, |edit| edit
                    .format_paragraph_runs_at(path, &mut |run| {
                        if let Err(error) = setter.apply_run(run, value) {
                            failure = Some(error);
                        }
                    })
                    .map(|_| ()))?;
                failure.map_or(Ok(()), Err)
            })
            .map_err(|e| refused(e, assignment))
    }
}
