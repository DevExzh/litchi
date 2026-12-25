//! Direct note formatting. Run boundaries, references, paragraph marks and
//! all unselected run properties survive a formatting-only change.

use super::inherit::Inherited;
use super::runs::{Note, PROPERTIES};
use super::{Edit, Error, NoteKind, Package, Refusal, Result, invalid_value};
use crate::UnderlineStyle;
use crate::properties::{self, Color, HalfPoints, Justification, Run};

/// Direct formatting for one note. Script-specific values take precedence
/// over general settings. Omitted fields preserve each target's formatting.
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
    /// Font for ASCII and high ANSI text.
    pub font_latin: Option<String>,
    /// East Asian font.
    pub font_east_asia: Option<String>,
    /// Complex-script font.
    pub font_complex_script: Option<String>,
    /// Complex-script bold.
    pub bold_complex_script: Option<bool>,
    /// Complex-script italic.
    pub italic_complex_script: Option<bool>,
    /// Complex-script size in half points.
    pub size_complex_script: Option<HalfPoints>,
    /// Paragraph base direction, true for right to left.
    pub bidi: Option<bool>,
    /// Paragraph alignment.
    pub justification: Option<Justification>,
}

impl NoteFormat {
    /// Check the supported direct note size and font family bounds.
    ///
    /// # Errors
    /// Returns a typed refusal for sizes outside 1–1638 points or a blank
    /// font, a font containing controls or one longer than 31 UTF-16 units.
    pub fn validate(&self) -> Result<()> {
        if self
            .size
            .into_iter()
            .chain(self.size_complex_script)
            .any(|size| !(2..=3276).contains(&size.0))
            || [
                &self.font,
                &self.font_latin,
                &self.font_east_asia,
                &self.font_complex_script,
            ]
            .into_iter()
            .flatten()
            .any(|font| {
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
            b"b" => self.bold.is_some(),
            b"bCs" => self.bold.or(self.bold_complex_script).is_some(),
            b"i" => self.italic.is_some(),
            b"iCs" => self.italic.or(self.italic_complex_script).is_some(),
            b"sz" => self.size.is_some(),
            b"szCs" => self.size.or(self.size_complex_script).is_some(),
            b"color" => self.color.is_some(),
            b"u" => self.underline.is_some(),
            b"rFonts" => {
                self.font.is_some()
                    || self.font_latin.is_some()
                    || self.font_east_asia.is_some()
                    || self.font_complex_script.is_some()
            },
            _ => false,
        }
    }

    fn apply(&self, run: &mut Run) {
        if let Some(bold) = self.bold {
            run.bold = Some(bold);
        }
        if let Some(value) = self.bold_complex_script.or(self.bold) {
            run.bold_complex_script = Some(value);
        }
        if let Some(italic) = self.italic {
            run.italic = Some(italic);
        }
        if let Some(value) = self.italic_complex_script.or(self.italic) {
            run.italic_complex_script = Some(value);
        }
        if let Some(size) = self.size {
            run.size = Some(size);
        }
        if let Some(value) = self.size_complex_script.or(self.size) {
            run.size_complex_script = Some(value);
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
        if let Some(font) = self.font_latin.as_ref().or(self.font.as_ref()) {
            let slots = run.fonts.get_or_insert_default();
            slots.ascii = Some(font.clone());
            slots.h_ansi = Some(font.clone());
            slots.ascii_theme = None;
            slots.h_ansi_theme = None;
        }
        if let Some(font) = self.font_east_asia.as_ref().or(self.font.as_ref()) {
            let slots = run.fonts.get_or_insert_default();
            slots.east_asia = Some(font.clone());
            slots.east_asia_theme = None;
        }
        if let Some(font) = self.font_complex_script.as_ref().or(self.font.as_ref()) {
            let slots = run.fonts.get_or_insert_default();
            slots.complex_script = Some(font.clone());
            slots.complex_script_theme = None;
        }
    }
}

fn splice_error(error: properties::SpliceError) -> Error {
    match error {
        properties::SpliceError::Refused(reason) => Error::Refused {
            position: 0,
            reason,
        },
        properties::SpliceError::Document(e) => Error::Document(e),
        properties::SpliceError::Transaction(e) => e,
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
        let mut inherited = match format.color {
            Some(_) => Some(Inherited::new(self.styles_payload()?)),
            None => None,
        };
        let mut output = Vec::new();
        let mut cursor = 0;
        let paragraphs = format.bidi.is_some() || format.justification.is_some();
        let strict = paragraphs && self.is_strict()?;
        for (index, paragraph) in note.paragraphs.iter().enumerate() {
            // Splice run bytes into their original paragraph before applying
            // its direct formatting. Both selectors use the original offsets.
            let mut local = Vec::new();
            let mut at = paragraph.range.start;
            while let Some(run) = runs.next_if(|r| r.paragraph == index) {
                if PROPERTIES
                    .iter()
                    .zip(run.counts)
                    .any(|(name, count)| count > 1 && format.writes(name))
                {
                    return Err(refused(Refusal::DuplicateProperty));
                }
                // A text fill or outline, the run's own or an inherited one,
                // would keep painting over the new color.
                if let Some(inherited) = &mut inherited
                    && (run.paint || inherited.paints(run, paragraph.style.as_ref()))
                {
                    return Err(refused(Refusal::UnmodelledProperty));
                }
                let bytes = &xml[run.range.clone()];
                let current = properties::parse_run(bytes, &run.bindings)?;
                let mut changed = current.clone();
                format.apply(&mut changed);
                if let Some(spliced) =
                    properties::splice_run(bytes, &current, &changed, &run.bindings, &xml)
                        .map_err(splice_error)?
                {
                    local.extend_from_slice(&xml[at..run.range.start]);
                    local.extend_from_slice(&spliced);
                    at = run.range.end;
                }
            }
            let bytes = if local.is_empty() {
                &xml[paragraph.range.clone()]
            } else {
                local.extend_from_slice(&xml[at..paragraph.range.end]);
                local.as_slice()
            };
            let mut spliced = None;
            if paragraphs {
                let current = properties::parse_paragraph(bytes, &paragraph.bindings)?;
                let mut changed = current.clone();
                changed.bidi = format.bidi.or(current.bidi);
                changed.justification = match (strict, format.justification) {
                    (true, Some(Justification::Left)) => Some(Justification::Start),
                    (true, Some(Justification::Right)) => Some(Justification::End),
                    (_, value) => value.or(current.justification),
                };
                spliced = properties::splice_paragraph(
                    bytes,
                    &current,
                    &changed,
                    strict,
                    &paragraph.bindings,
                    &xml,
                )
                .map_err(splice_error)?;
            }
            if spliced.is_some() || !local.is_empty() {
                output.extend_from_slice(&xml[cursor..paragraph.range.start]);
                output.extend_from_slice(spliced.as_deref().unwrap_or(bytes));
                cursor = paragraph.range.end;
            }
        }
        if cursor != 0 {
            output.extend_from_slice(&xml[cursor..]);
            self.replace_part(&name, output)?;
        }
        Ok(self)
    }
}
