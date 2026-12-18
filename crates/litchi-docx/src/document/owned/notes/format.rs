//! Direct note text formatting. Run boundaries, references, paragraph marks,
//! and all unselected run properties survive a formatting-only change.

use super::cascade::{Selection, Styles};
use super::runs::{Note, complex};
use super::{
    Edit, Error, NoteKind, Package, Result, find_note, invalid_value, not_found, part_scan,
};
use crate::UnderlineStyle;
use crate::properties::{self, Color, HalfPoints, Run};

/// Direct formatting to apply to the runs of a single note.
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

    /// Whether the change to `run` depends on the scripts and font slots its
    /// styles select: only a value the run already states directly may
    /// still need its complex-script or other font slots.
    fn depends_on_scripts(&self, run: &Run) -> bool {
        self.bold.is_some_and(|bold| run.bold == Some(bold))
            || self.italic.is_some_and(|italic| run.italic == Some(italic))
            || self.size.is_some_and(|size| run.size == Some(size))
            || self.font.as_ref().is_some_and(|font| {
                run.fonts.as_ref().is_some_and(|slots| {
                    slots.ascii.as_ref().or(slots.h_ansi.as_ref()) == Some(font)
                })
            })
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

    fn apply(&self, run: &mut Run, selection: &Selection, text: &str) -> Result<()> {
        let scripts = selection.cs || selection.rtl || text.chars().any(complex_character);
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
            if latin != Some(font) || !selection.matches_font(text, font)? {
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
        Ok(())
    }
}

impl Edit<Package> {
    /// Apply direct formatting to every run of a footnote or endnote that
    /// holds text, including empty text, and to every run of the note's
    /// own paragraphs, so the run a later text replacement keeps carries
    /// it too. The reference mark's run is left alone.
    ///
    /// # Errors
    /// Returns [`Refusal::BlockNotFound`](crate::Refusal) for an unknown
    /// note and a typed refusal for a run outside WordprocessingML, a
    /// compatibility block in a run's properties that may select another
    /// value, script or font slots the styles do not settle, or an inexact
    /// property splice.
    pub fn format_note(
        &mut self,
        kind: NoteKind,
        id: u32,
        format: &NoteFormat,
    ) -> Result<&mut Self> {
        format.validate()?;
        let (name, xml) = self.notes_part(kind)?;
        // The note the text replacement resolves.
        let tree = part_scan::scan(&xml, 1).map_err(Error::Document)?;
        let start = find_note(&tree, kind, id)
            .map(|note| tree.elements[note].start)
            .ok_or_else(not_found)?;
        let note = Note::scan(&xml, kind, start)?;
        let mut styles = None;
        let mut output = Vec::new();
        let mut cursor = 0;
        for run in note.targets() {
            // A compatibility block in the run's properties may hold a
            // value a consumer selects instead of the one written here.
            if !run.word || run.alternatives.iter().any(|name| format.writes(name)) {
                return Err(complex());
            }
            let bytes = &xml[run.range.clone()];
            let bindings = &run.bindings;
            let current = properties::parse_run(bytes, bindings)?;
            let selections = if format.depends_on_scripts(&current) {
                if !run.alternatives.is_empty() {
                    return Err(complex());
                }
                let paragraph = note.paragraph_style(run)?;
                let styles = match &styles {
                    Some(styles) => styles,
                    None => styles.insert(Styles::load(self.note_styles()?.as_ref())),
                };
                styles.selections(&current, paragraph)?
            } else {
                vec![Selection::default()]
            };
            // Every reading of the styles must call for the same change.
            let mut changed = None;
            for selected in selections {
                let mut candidate = current.clone();
                format.apply(&mut candidate, &selected, &run.text)?;
                if changed
                    .as_ref()
                    .is_some_and(|changed| *changed != candidate)
                {
                    return Err(complex());
                }
                changed = Some(candidate);
            }
            let changed = changed.ok_or_else(complex)?;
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

// ECMA-376 §17.3.2.7 and §17.3.2.30 allow cs and rtl to force the
// complex-script properties for the entire run. Without an override, only
// text in complex-script ranges needs the extra bold, italic and size slots.
fn complex_character(c: char) -> bool {
    matches!(u32::from(c),
        0x0590..=0x109f | 0x1780..=0x18af | 0x1900..=0x1c7f | 0x1cc0..=0x1cff |
        0xa800..=0xa95f | 0xa980..=0xaaff | 0xabc0..=0xabff | 0xfb1d..=0xfdff | 0xfe70..=0xfeff |
        0x10800..=0x11fff | 0x1e800..=0x1eeff)
}

impl Selection {
    /// Compare only slots used by this run. A script override wins over
    /// character classification. Keep complex-script counterparts in sync
    /// for mixed text even when the producer omitted the script flag.
    fn matches_font(&self, text: &str, font: &str) -> Result<bool> {
        let slots = &self.fonts;
        let cs =
            slots.complex_script.as_deref() == Some(font) && slots.complex_script_theme.is_none();
        if self.cs || self.rtl {
            return Ok(cs);
        }
        let ascii = slots.ascii.as_deref() == Some(font) && slots.ascii_theme.is_none();
        let ansi = slots.h_ansi.as_deref() == Some(font) && slots.h_ansi_theme.is_none();
        let east = slots.east_asia.as_deref() == Some(font) && slots.east_asia_theme.is_none();
        let times = slots.east_asia.as_deref() == Some("Times New Roman")
            && slots.east_asia_theme.is_none()
            && ascii
            && ansi;
        for c in text.chars() {
            if !cs && complex_character(c) {
                return Ok(false);
            }
            if times || (ascii && ansi && east) {
                continue;
            }
            let matches = match u32::from(c) {
                0..=0x7f | 0x590..=0x7bf | 0xfb1d..=0xfdff | 0xfe70..=0xfefe => ascii,
                _ if east == ansi => ansi,
                value if self.east_asian_font(value)? => east,
                _ => ansi,
            };
            if !matches {
                return Ok(false);
            }
        }
        Ok(true)
    }

    // [MS-OI29500] 2.1.88. Word classifies UTF-16 surrogate pairs in
    // the East Asian slot. Unlisted ranges use the high ANSI slot.
    fn east_asian_font(&self, value: u32) -> Result<bool> {
        if matches!(value,0x1100..=0x11ff | 0x2f00..=0x2fdf | 0x2ff0..=0x319f |
            0x3200..=0x4dbf | 0x4e00..=0x9faf | 0xa000..=0xa4cf | 0xac00..=0xd7af |
            0xf900..=0xfaff | 0xfe30..=0xfe6f | 0xff00..=0xffef | 0x10000..)
        {
            return Ok(true);
        }
        if self.fonts.hint != Some(properties::FontHint::EastAsia) {
            return Ok(false);
        }
        match value {
            0xa1
            | 0xa4
            | 0xa7..=0xa8
            | 0xaa
            | 0xad
            | 0xaf..=0xb4
            | 0xb6..=0xba
            | 0xbc..=0xbf
            | 0xd7
            | 0xf7
            | 0x2b0..=0x3cf
            | 0x400..=0x4ff
            | 0x2000..=0x27bf
            | 0x2e80..=0x2eff
            | 0xe000..=0xf8ff
            | 0xfb00..=0xfb1c => Ok(true),
            0xe0..=0xe1
            | 0xe8..=0xea
            | 0xec..=0xed
            | 0xf2..=0xf3
            | 0xf9..=0xfa
            | 0xfc
            | 0x100..=0x2af
            | 0x1e00..=0x1eff => {
                let language = self.east_language.as_deref().ok_or_else(complex)?;
                if language
                    .split('-')
                    .next()
                    .is_some_and(|s| s.eq_ignore_ascii_case("zh"))
                {
                    Ok(true)
                } else if (0x100..=0x2af).contains(&value) {
                    // The installed font's Chinese5 or GB2312 charset can
                    // override the language. Neither slot is safe to assume.
                    Err(complex())
                } else {
                    Ok(false)
                }
            },
            _ => Ok(false),
        }
    }
}
