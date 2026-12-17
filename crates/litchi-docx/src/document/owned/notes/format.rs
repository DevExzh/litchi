//! Direct note text formatting. Run boundaries, references, paragraph marks,
//! and all unselected run properties survive a formatting-only change.

use super::guard::{Target, complex};
use super::{Edit, Error, NoteKind, Package, Result, invalid_value, part_scan};
use crate::UnderlineStyle;
use crate::properties::{self, Color, HalfPoints, Run};

/// Direct formatting to apply to every text run of a single note.
/// Omitted fields keep each run's existing properties.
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

    fn apply(&self, run: &mut Run, text: &str) {
        // A Latin-only run with the requested value need not materialize
        // absent script overrides. Never assume that for RTL or non-ASCII text.
        let scripts =
            !text.is_ascii() || run.right_to_left == Some(true) || run.complex_script == Some(true);
        if let Some(bold) = self.bold
            && (run.bold != Some(bold) || scripts || run.bold_complex_script.is_some())
        {
            run.bold = Some(bold);
            run.bold_complex_script = Some(bold);
        }
        if let Some(italic) = self.italic
            && (run.italic != Some(italic) || scripts || run.italic_complex_script.is_some())
        {
            run.italic = Some(italic);
            run.italic_complex_script = Some(italic);
        }
        if let Some(size) = self.size
            && (run.size != Some(size) || scripts || run.size_complex_script.is_some())
        {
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
            if scripts
                || slots.ascii.as_ref() != Some(font)
                || slots.h_ansi.as_ref().is_some_and(|name| name != font)
                || slots.ascii_theme.is_some()
                || slots.h_ansi_theme.is_some()
                || slots.complex_script_theme.is_some()
                || slots.east_asia_theme.is_some()
                || slots
                    .complex_script
                    .as_ref()
                    .is_some_and(|name| name != font)
                || slots.east_asia.as_ref().is_some_and(|name| name != font)
            {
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
}

impl Edit<Package> {
    /// Apply direct formatting to the text of a footnote or endnote.
    /// Reference marks and empty runs are left alone.
    ///
    /// # Errors
    /// Returns a typed refusal for an ambiguous part or note, an unsupported
    /// run structure, a note without text, or an inexact property splice.
    pub fn format_note(
        &mut self,
        kind: NoteKind,
        id: u32,
        format: &NoteFormat,
    ) -> Result<&mut Self> {
        format.validate()?;
        let (name, xml) = self.note_target(kind)?;
        let target = Target::resolve(&xml, kind, id, self.is_strict()?)?;
        let mut output = Vec::new();
        let mut cursor = 0;
        let mut found = false;
        for &at in &target.runs {
            let run = &target.tree.elements[at];
            let bytes = &xml[run.start..run.end];
            let text = part_scan::run_text(bytes, &[])?;
            if text.is_empty()
                && !target.tree.children(at).any(|child| {
                    matches!(
                        target.tree.elements[child].local.as_ref(),
                        b"br" | b"tab" | b"cr"
                    )
                })
            {
                continue;
            }
            found |= !text.is_empty();
            let bindings = target.tree.bindings(at);
            let current = properties::parse_run(bytes, &bindings)?;
            let mut changed = current.clone();
            format.apply(&mut changed, &text);
            if let Some(spliced) = properties::splice_run(bytes, &current, &changed, &bindings)
                .map_err(|e| match e {
                    properties::SpliceError::Refused(reason) => Error::Refused {
                        position: 0,
                        reason,
                    },
                    properties::SpliceError::Document(e) => Error::Document(e),
                    properties::SpliceError::Transaction(e) => e,
                })?
            {
                output.extend_from_slice(&xml[cursor..run.start]);
                output.extend_from_slice(&spliced);
                cursor = run.end;
            }
        }
        if !found {
            return Err(complex());
        }
        if cursor != 0 {
            output.extend_from_slice(&xml[cursor..]);
            self.replace_part(&name, output)?;
        }
        Ok(self)
    }
}
