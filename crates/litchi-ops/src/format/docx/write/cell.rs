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
        use litchi_docx::properties::{Cell, Paragraph, Run};
        let mut direct = false;
        let mut text = false;
        let mut fit = None;
        for a in assignments {
            match a.setter() {
                Setter::TableLayout(_) => {},
                Setter::CellText => self
                    .apply_element(path, TargetKind::Cell, a)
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
            let staged = both!(self, |edit| edit
                .format_cell_at(path, &mut apply)
                .map(|_| ())
                .map_err(Error::from));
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
                        paragraph_error = Some(error);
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
                        run_error = Some(error);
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
            let staged = both!(self, |edit| if needs_runs {
                edit.format_cell_text_at(path, &mut paragraph, &mut run, fit)
            } else {
                edit.format_cell_prose_at(path, &mut paragraph, &mut run)
            }
            .map(|_| ())
            .map_err(Error::from));
            paragraph_error.or(run_error).map_or(staged, Err)?;
        }
        Ok(())
    }
}
