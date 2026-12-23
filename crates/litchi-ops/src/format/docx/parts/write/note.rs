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
    let mut all_fonts = false;
    for (i, assignment) in assignments.iter().enumerate() {
        let name = assignment.entry.spec.name;
        // General formatting also writes the corresponding script slots.
        if assignments[..i].iter().any(|other| {
            let key = other.entry.spec.name;
            key == name
                || name.split_once('.').is_some_and(|(base, _)| base == key)
                || key.split_once('.').is_some_and(|(base, _)| base == name)
        }) {
            return Err(error(
                Code::InvalidValue,
                "repeated or conflicting note formatting",
            )
            .with_property_wire(name));
        }
        all_fonts |= name == "font";
        stage(assignment, operation, |setter, value| match setter {
            PartSetter::Text => {
                text = Some(text_of(value).unwrap_or_default());
                Ok(())
            },
            PartSetter::Paragraph(setter) => setter.apply_paragraph(&mut paragraph, value),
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
    let mut change = NoteFormat::default();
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
        if all_fonts {
            change.font = fonts.ascii;
        } else {
            change.font_latin = fonts.ascii;
            change.font_east_asia = fonts.east_asia;
            change.font_complex_script = fonts.complex_script;
        }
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
