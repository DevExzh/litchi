//! Direct note text formatting. Run boundaries, references, paragraph marks,
//! and all unselected run properties survive a formatting-only change.

use super::guard::{Target, complex};
use super::{Edit, Error, NoteKind, Package, Result, invalid_value, part_scan};
use crate::UnderlineStyle;
use crate::properties::{self, Color, HalfPoints, Run};
use crate::styles::{Type, catalog::Catalog};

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

    fn apply(&self, run: &mut Run, scripts: bool, text: &str) {
        if let Some(bold) = self.bold
            && (run.bold != Some(bold) || scripts)
        {
            run.bold = Some(bold);
            run.bold_complex_script = Some(bold);
        }
        if let Some(italic) = self.italic
            && (run.italic != Some(italic) || scripts)
        {
            run.italic = Some(italic);
            run.italic_complex_script = Some(italic);
        }
        if let Some(size) = self.size
            && (run.size != Some(size) || scripts)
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
            let latin = slots.ascii.as_ref().or(slots.h_ansi.as_ref());
            if scripts
                || latin != Some(font)
                || (text.chars().any(|c| !c.is_ascii()) && slots.h_ansi.as_ref() != Some(font))
                || (text.chars().any(|c| c.is_ascii()) && slots.ascii.as_ref() != Some(font))
                || slots.ascii_theme.is_some()
                || slots.h_ansi_theme.is_some()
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
        let target = Target::resolve(&xml, kind, id, true)?;
        if target.rich || target.runs.is_empty() {
            return Err(complex());
        }
        let styles = Scripts::new(self.style_catalog()?)?;
        let mut output = Vec::new();
        let mut cursor = 0;
        for run in &target.runs {
            let bytes = &xml[run.range.clone()];
            let text = &target.text[run.characters.clone()];
            let bindings = run.bindings.as_deref().ok_or_else(complex)?;
            let current = properties::parse_run(bytes, bindings)?;
            let mut changed = current.clone();
            format.apply(
                &mut changed,
                styles.required(&current, run.paragraph_style.as_deref(), text)?,
                text,
            );
            if let Some(spliced) = properties::splice_run(bytes, &current, &changed, bindings)
                .map_err(|e| match e {
                    properties::SpliceError::Refused(reason) => Error::Refused {
                        position: 0,
                        reason,
                    },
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

/// For a Latin run the ordinary properties suffice only if neither the
/// direct formatting nor the applicable styles select complex script.
#[derive(Default)]
struct Selection {
    cs: Option<bool>,
    rtl: Option<bool>,
}

impl Selection {
    fn inherit(&mut self, props: &Run) {
        self.cs = self.cs.or(props.complex_script);
        self.rtl = self.rtl.or(props.right_to_left);
    }
}

struct Scripts {
    catalog: Option<Catalog>,
    defaults: Selection,
}

impl Scripts {
    fn new(catalog: Option<Catalog>) -> Result<Self> {
        let mut defaults = Selection::default();
        if let Some(styles) = &catalog {
            let tree = part_scan::scan_kept(styles.xml(), 4, |name| name == b"docDefaults")?;
            if let Some(mark) = tree
                .child(0, b"docDefaults")
                .and_then(|at| tree.child(at, b"rPrDefault"))
                .and_then(|at| tree.child(at, b"rPr"))
            {
                let flag = |key: &[u8]| {
                    tree.child(mark, key)
                        .and_then(|index| part_scan::on_off(tree.elements[index].attribute(b"val")))
                };
                defaults.cs = flag(b"cs");
                defaults.rtl = flag(b"rtl");
            }
        }
        Ok(Self { catalog, defaults })
    }

    fn required(&self, run: &Run, paragraph: Option<&str>, text: &str) -> Result<bool> {
        // Basic Latin, Latin-1, Latin Extended A/B, combining accents and
        // Latin Extended Additional share the ordinary Word font slots.
        if !text
            .chars()
            .all(|c| matches!(c,'\0'..='\u{024f}'|'\u{0300}'..='\u{036f}'|'\u{1e00}'..='\u{1eff}'))
        {
            return Ok(true);
        }
        let mut selected = Selection::default();
        selected.inherit(run);
        if let Some(catalog) = &self.catalog {
            for (id, kind) in [
                (run.style.as_deref(), Type::Character),
                (paragraph, Type::Paragraph),
            ] {
                let mut next = id.and_then(|key| catalog.get(key)).or_else(|| {
                    catalog
                        .entries()
                        .iter()
                        .find(|entry| entry.is_default() && entry.kind() == Some(kind))
                });
                let mut depth = 0;
                while let Some(entry) = next {
                    depth += 1;
                    if depth > 128 {
                        return Err(complex());
                    }
                    selected.inherit(&catalog.run_properties(entry)?);
                    next = entry.based_on().and_then(|key| catalog.get(key));
                }
            }
        }
        Ok(selected.cs.or(self.defaults.cs) == Some(true)
            || selected.rtl.or(self.defaults.rtl) == Some(true))
    }
}

impl crate::footnote::Note {
    /// Whether one note addition followed by whole-note formatting can
    /// reproduce this note. Validate the physical identity before projecting
    /// text, so hidden alternatives and duplicate ids cannot redirect replay.
    #[must_use]
    pub fn can_replay(&self, kind: NoteKind) -> bool {
        self.replayable(kind).unwrap_or(false)
    }

    fn replayable(&self, kind: NoteKind) -> Result<bool> {
        let xml = self.original_part().ok_or_else(complex)?;
        let target = Target::resolve(&xml, kind, self.id(), true)?;
        if target.rich || target.lossy || target.runs.len() > 1 || target.text != self.run_text()? {
            return Ok(false);
        }
        let Some(span) = target.runs.first() else {
            return Ok(true);
        };
        let current = properties::parse_run(
            &xml[span.range.clone()],
            span.bindings.as_deref().ok_or_else(complex)?,
        )?;
        if self.first_text_properties()?.as_ref() != Some(&current) {
            return Ok(false);
        }
        let format = NoteFormat {
            bold: current.bold,
            italic: current.italic,
            size: current.size,
            color: current.color,
            underline: current.underline.map(|line| line.style),
            font: current
                .fonts
                .as_ref()
                .and_then(|fonts| fonts.ascii.clone().or_else(|| fonts.h_ansi.clone())),
        };
        format.validate()?;
        let mut reproduced = Run::default();
        format.apply(&mut reproduced, true, &target.text);
        // A Latin-only run may omit the unused script counterparts. A
        // conflicting explicit override, style or effect is not replayable.
        if !Scripts::new(None)?.required(&current, None, &target.text)? {
            if current.bold_complex_script.is_none() {
                reproduced.bold_complex_script = None;
            }
            if current.italic_complex_script.is_none() {
                reproduced.italic_complex_script = None;
            }
            if current.size_complex_script.is_none() {
                reproduced.size_complex_script = None;
            }
            if let (Some(old), Some(new)) = (&current.fonts, &mut reproduced.fonts) {
                if old.complex_script.is_none() {
                    new.complex_script = None;
                }
                if old.east_asia.is_none() {
                    new.east_asia = None;
                }
            }
        }
        Ok(current == reproduced)
    }
}
