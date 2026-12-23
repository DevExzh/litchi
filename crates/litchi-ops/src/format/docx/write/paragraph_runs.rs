//! Apply one character assignment to a whole main-story paragraph.

use super::{Assignment, Operation, Result, Selection, Target, WorkEdit, WriteSelection};
use litchi_docx::document::{ElementPath, ElementStep};

impl WorkEdit {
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
    }
}
