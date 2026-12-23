//! Stage direct cell properties and paragraph and run shortcuts.

use super::super::setters::bool_value;
use super::{
    Assignment, Error, Operation, Props, Result, Setter, TargetKind, WorkEdit, admit_assignments,
    property_error,
};

impl WorkEdit {
    pub(in super::super) fn seed_cell(
        &mut self,
        path: &litchi_docx::document::ElementPath,
        props: &Props<'_>,
    ) -> Result<()> {
        if !props.is_empty() {
            self.format_cell(path, &admit_assignments(TargetKind::Cell, props)?)?;
        }
        Ok(())
    }

    pub(super) fn format_cell(
        &mut self,
        path: &litchi_docx::document::ElementPath,
        assignments: &[Assignment<'_>],
    ) -> Result<()> {
        CellEdit::Body(self).apply(path, assignments)
    }
}

pub(super) enum CellEdit<'a> {
    Body(&'a mut WorkEdit),
    Story(&'a mut litchi_docx::document::raw::Tree),
}

impl CellEdit<'_> {
    pub(super) fn apply(
        &mut self,
        path: &litchi_docx::document::ElementPath,
        assignments: &[Assignment<'_>],
    ) -> Result<()> {
        use litchi_docx::properties::{Cell, Paragraph, Run};
        let mut direct = false;
        let mut text = false;
        let mut fit = None;
        for a in assignments {
            match a.setter() {
                Setter::TableLayout(_) => {},
                Setter::CellText => match self {
                    Self::Body(edit) => edit.apply_element(path, TargetKind::Cell, a),
                    Self::Story(story) => a.entry.prepare(Operation::Set, &a.value, |_, v| {
                        story
                            .replace_cell_text_at(path, super::text_value(v)?)
                            .map_err(|e| story_refusal(e.into(), a))?;
                        Ok(())
                    }),
                }
                .map_err(|error| property_error(error, &a.key))?,
                Setter::CellFitRuns => {
                    fit = Some(a.entry.prepare(Operation::Set, &a.value, |_, value| {
                        Ok(bool_value(value)?.unwrap_or(false))
                    })?)
                },
                s if s.cell_text() => text = true,
                _ => direct = true,
            }
        }
        if direct {
            let mut result = Ok(());
            let mut apply = |cell: &mut Cell| {
                for a in assignments {
                    let s = a.setter();
                    if !s.cell_text()
                        && !matches!(
                            s,
                            Setter::CellText | Setter::CellFitRuns | Setter::TableLayout(_)
                        )
                    {
                        result = a
                            .entry
                            .prepare(Operation::Set, &a.value, |s, v| s.apply_cell(cell, v))
                            .map_err(|error| property_error(error, &a.key));
                        if result.is_err() {
                            break;
                        }
                    }
                }
            };
            let staged = match self {
                Self::Body(edit) => both!(edit, |edit| edit
                    .format_cell_at(path, &mut apply)
                    .map(|_| ())),
                Self::Story(story) => story.format_cell_at(path, &mut apply).map(|_| ()),
            }
            .map_err(Error::from);
            result.and(staged.map_err(|error| super::table::direct_error(error, assignments)))?;
        }
        if text || fit.is_some() {
            let mut paragraph_error = None;
            let mut run_error = None;
            let mut paragraph = |p: &mut Paragraph| {
                for a in assignments {
                    if matches!(
                        a.setter(),
                        Setter::ParagraphAlign | Setter::ParagraphDirection
                    ) && let Err(error) = a.entry.prepare(Operation::Set, &a.value, |s, v| {
                        s.apply_paragraph(p, v)?;
                        if s == Setter::ParagraphDirection && (v.is_some() || p.mark.is_some()) {
                            Setter::RunDirection.apply_run(p.mark.get_or_insert_default(), v)?;
                        }
                        Ok(())
                    }) {
                        paragraph_error = Some(property_error(error, &a.key));
                        break;
                    }
                }
            };
            let mut run = |r: &mut Run| {
                for a in assignments {
                    let s = a.setter();
                    if s.cell_text()
                        && s != Setter::ParagraphAlign
                        && let Err(error) = a.entry.prepare(Operation::Set, &a.value, |s, v| {
                            let s = if s == Setter::ParagraphDirection {
                                Setter::RunDirection
                            } else {
                                s
                            };
                            s.apply_run(r, v)
                        })
                    {
                        run_error = Some(property_error(error, &a.key));
                        break;
                    }
                }
            };
            let needs_runs = fit.is_some()
                || assignments.iter().any(|a| {
                    let s = a.setter();
                    s.cell_text()
                        && !matches!(s, Setter::ParagraphAlign | Setter::ParagraphDirection)
                });
            let staged = match self {
                Self::Story(story) => story
                    .format_cell_text_at(path, &mut paragraph, &mut run, fit, !needs_runs)
                    .map(|_| ()),
                Self::Body(edit) => both!(edit, |edit| if needs_runs {
                    edit.format_cell_text_at(path, &mut paragraph, &mut run, fit)
                } else {
                    edit.format_cell_prose_at(path, &mut paragraph, &mut run)
                }
                .map(|_| ())),
            }
            .map_err(Error::from);
            let staged = staged.map_err(|error| {
                if matches!(self, Self::Story(_))
                    && let Some(a) = assignments
                        .iter()
                        .find(|a| a.setter() == Setter::CellFitRuns)
                        .or_else(|| {
                            assignments.iter().find(|a| {
                                a.setter().cell_text() && a.setter() != Setter::ParagraphAlign
                            })
                        })
                        .or_else(|| assignments.iter().find(|a| a.setter().cell_text()))
                {
                    return story_refusal(error, a);
                }
                error
            });
            paragraph_error.or(run_error).map_or(staged, Err)?;
        }
        Ok(())
    }
}

fn story_refusal(error: Error, assignment: &Assignment<'_>) -> Error {
    if matches!(
        error.code(),
        crate::Code::UnsupportedCapability | crate::Code::UnsupportedType
    ) {
        return super::table::unsupported(assignment.key.as_str(), error.message());
    }
    error
}
