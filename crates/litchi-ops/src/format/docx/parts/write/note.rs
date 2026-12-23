//! Shared preparation for adding a note and formatting an existing one.

use super::{
    Assignment, Code, Operation, PartSetter, Result, Scalar, error, note_format_error, stage,
    text_of,
};
use litchi_docx::document::{Edit, NoteFormat, NoteKind};
use litchi_docx::properties::{Paragraph, Run};

pub(super) fn prepare(
    assignments: &[Assignment<'_, '_>],
    operation: Operation,
) -> Result<(Option<String>, NoteFormat)> {
    let mut text = None;
    let mut paragraph = Paragraph::default();
    let mut run = Run::default();
    let mut change = NoteFormat::default();
    for (i, assignment) in assignments.iter().enumerate() {
        let name = assignment.entry.spec.name;
        if assignments[..i]
            .iter()
            .any(|other| other.entry.spec.name == name)
        {
            return Err(
                error(Code::InvalidValue, "repeated note property").with_property_wire(name)
            );
        }
        stage(assignment, operation, |setter, value| match setter {
            PartSetter::Text => {
                text = Some(text_of(value).unwrap_or_default());
                Ok(())
            },
            PartSetter::Paragraph(setter) => setter.apply_paragraph(&mut paragraph, value),
            // The general font is the fallback for all four slots. Keep
            // it separate from the Latin override until each run is edited.
            PartSetter::Run(_) if name == "font" => {
                change.font = text_of(value);
                Ok(())
            },
            PartSetter::Run(setter) => {
                if let Some(Scalar::Length(length)) = value
                    && length.emu() % 6350 != 0
                {
                    return Err(error(
                        Code::InvalidValue,
                        "note font sizes require whole half points",
                    ));
                }
                setter.apply_run(&mut run, value)
            },
            _ => Err(error(Code::InternalError, "unknown note property")),
        })?;
    }
    change.bidi = paragraph.bidi;
    change.justification = paragraph.justification;
    change.bold = run.bold;
    change.italic = run.italic;
    change.size = run.size;
    change.bold_complex_script = run.bold_complex_script;
    change.italic_complex_script = run.italic_complex_script;
    change.size_complex_script = run.size_complex_script;
    change.color = run.color;
    change.underline = run.underline.map(|line| line.style);
    if let Some(fonts) = run.fonts {
        change.font_latin = fonts.ascii;
        change.font_east_asia = fonts.east_asia;
        change.font_complex_script = fonts.complex_script;
    }
    Ok((text, change))
}

pub(super) fn apply(edit: &mut Edit, kind: NoteKind, id: u32, change: &NoteFormat) -> Result<()> {
    if change != &NoteFormat::default() {
        edit.format_note(kind, id, change)
            .map_err(note_format_error)?;
    }
    Ok(())
}
