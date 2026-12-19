//! Direct note formatting. Run boundaries, references, paragraph marks and
//! all unselected run properties survive a formatting-only change.

use super::inherit::Inherited;
use super::runs::{Note, PROPERTIES};
use super::{Edit, Error, NoteKind, Package, Refusal, Result, invalid_value};
use crate::UnderlineStyle;
use crate::properties::{self, Color, HalfPoints, Run};

/// Direct formatting to apply to the runs of a single note.
/// Omitted fields keep each run's existing properties. Each value is
/// written to the ordinary and the complex-script slot alike, as Word does
/// for a formatted selection, so text of any script shows it.
#[derive(Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct NoteFormat {
    /// Bold for ordinary and complex-script text.
    pub bold: Option<bool>,
    /// Italic for ordinary and complex-script text.
    pub italic: Option<bool>,
    /// Underline style. The underline's own color is preserved.
    pub underline: Option<UnderlineStyle>,
    /// Ordinary and complex-script font size in half points.
    pub size: Option<HalfPoints>,
    /// Text color.
    pub color: Option<Color>,
    /// Family for all four font slots, replacing their theme choices.
    pub font: Option<String>,
}

impl NoteFormat {
    /// Check the supported direct note size and font family bounds.
    ///
    /// # Errors
    /// Returns a typed refusal for sizes outside 1–1638 points or a blank
    /// font, a font containing controls or one longer than 31 UTF-16 units.
    pub fn validate(&self) -> Result<()> {
        if self.size.is_some_and(|size| !(2..=3276).contains(&size.0))
            || self.font.as_ref().is_some_and(|font| {
                font.trim().is_empty()
                    || font.chars().any(char::is_control)
                    || font.encode_utf16().count() > 31
            })
        {
            return Err(invalid_value());
        }
        Ok(())
    }

    /// Whether the change writes the run property element `name`.
    fn writes(&self, name: &[u8]) -> bool {
        match name {
            b"b" | b"bCs" => self.bold.is_some(),
            b"i" | b"iCs" => self.italic.is_some(),
            b"sz" | b"szCs" => self.size.is_some(),
            b"color" => self.color.is_some(),
            b"u" => self.underline.is_some(),
            b"rFonts" => self.font.is_some(),
            _ => false,
        }
    }

    fn apply(&self, run: &mut Run) {
        if let Some(bold) = self.bold {
            run.bold = Some(bold);
            run.bold_complex_script = Some(bold);
        }
        if let Some(italic) = self.italic {
            run.italic = Some(italic);
            run.italic_complex_script = Some(italic);
        }
        if let Some(size) = self.size {
            run.size = Some(size);
            run.size_complex_script = Some(size);
        }
        if let Some(color) = self.color {
            run.color = Some(color);
        }
        if let Some(style) = self.underline {
            run.underline
                .get_or_insert(crate::paragraph::RunUnderline {
                    style,
                    color: None,
                    theme_color: None,
                    theme_tint: None,
                    theme_shade: None,
                })
                .style = style;
        }
        if let Some(font) = &self.font {
            let slots = run.fonts.get_or_insert_default();
            slots.ascii = Some(font.clone());
            slots.h_ansi = Some(font.clone());
            slots.east_asia = Some(font.clone());
            slots.complex_script = Some(font.clone());
            slots.ascii_theme = None;
            slots.h_ansi_theme = None;
            slots.east_asia_theme = None;
            slots.complex_script_theme = None;
        }
    }
}

impl Edit<Package> {
    /// Apply direct formatting to every run of a footnote or endnote except
    /// the reference mark's, so the run a later text replacement keeps
    /// carries it too. A run whose slots already hold every value keeps its
    /// bytes.
    ///
    /// Only a plain note is admitted: one whose paragraphs hold direct runs
    /// of text, tabs and breaks with inert markers, in a notes part the main
    /// document alone references, under an identifier unique in the part.
    ///
    /// # Errors
    /// Returns [`Refusal::BlockNotFound`] for an unknown note,
    /// [`Refusal::AmbiguousCompositeSelector`] for an identifier that is
    /// repeated or disagrees with the note catalog,
    /// [`Refusal::StoryReference`] for a notes part with another owner,
    /// [`Refusal::ComplexContent`] for any structure outside plain runs,
    /// [`Refusal::ComplexRun`] for a note without a run to format,
    /// [`Refusal::DuplicateProperty`] for a run repeating a property the
    /// change writes, [`Refusal::UnmodelledProperty`] for a color change on
    /// a run painted by a Word 2010 text fill or outline, its own or one it
    /// inherits from its character style, its paragraph's style or the
    /// document defaults, and [`Refusal::InvalidPropertyValue`] for an
    /// unsupported value.
    pub fn format_note(
        &mut self,
        kind: NoteKind,
        id: u32,
        format: &NoteFormat,
    ) -> Result<&mut Self> {
        format.validate()?;
        let (name, xml) = self.note_target(kind)?;
        let note = Note::admit(&xml, kind, id)?;
        let refused = |reason| Error::Refused {
            position: 0,
            reason,
        };
        let mut runs = note.runs.iter().filter(|run| !run.mark).peekable();
        if runs.peek().is_none() {
            return Err(refused(Refusal::ComplexRun));
        }
        // Only a color change reads the styles part.
        let inherited = match format.color {
            Some(_) => Some(Inherited::new(self.styles_payload()?)),
            None => None,
        };
        let mut output = Vec::new();
        let mut cursor = 0;
        for run in runs {
            if PROPERTIES
                .iter()
                .zip(run.counts)
                .any(|(name, count)| count > 1 && format.writes(name))
            {
                return Err(refused(Refusal::DuplicateProperty));
            }
            // A text fill or outline, the run's own or an inherited one,
            // would keep painting over the new color.
            if let Some(inherited) = &inherited
                && (run.paint
                    || inherited.paints(
                        run,
                        note.paragraphs
                            .get(run.paragraph)
                            .map_or(&[], Vec::as_slice),
                    ))
            {
                return Err(refused(Refusal::UnmodelledProperty));
            }
            let bytes = &xml[run.range.clone()];
            let current = properties::parse_run(bytes, &run.bindings)?;
            let mut changed = current.clone();
            format.apply(&mut changed);
            if let Some(spliced) = properties::splice_run(bytes, &current, &changed, &run.bindings)
                .map_err(|e| match e {
                    properties::SpliceError::Refused(reason) => refused(reason),
                    properties::SpliceError::Document(e) => Error::Document(e),
                    properties::SpliceError::Transaction(e) => e,
                })?
            {
                output.extend_from_slice(&xml[cursor..run.range.start]);
                output.extend_from_slice(&spliced);
                cursor = run.range.end;
            }
        }
        if cursor != 0 {
            output.extend_from_slice(&xml[cursor..]);
            self.replace_part(&name, output)?;
        }
        Ok(self)
    }
}
