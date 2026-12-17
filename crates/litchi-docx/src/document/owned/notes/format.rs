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

    fn apply(&self, run: &mut Run, selection: &Selection, text: &str) {
        let scripts = selection.cs == Some(true)
            || selection.rtl == Some(true)
            || text.chars().any(complex_character);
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
                || (text.chars().any(|c| east_asian_font(c, selection.hint))
                    && (slots.east_asia.as_ref() != Some(font) || slots.east_asia_theme.is_some()))
                || (!text.is_ascii() && slots.h_ansi.as_ref() != Some(font))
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
        let styles = RunStyles::new(self.style_catalog()?)?;
        let mut output = Vec::new();
        let mut cursor = 0;
        for run in &target.runs {
            let bytes = &xml[run.range.clone()];
            let text = &target.text[run.characters.clone()];
            let bindings = run.bindings.as_deref().ok_or_else(complex)?;
            let current = properties::parse_run(bytes, bindings)?;
            let mut changed = current.clone();
            let mut direct = Selection::default();
            direct.inherit(&current);
            let selected = styles.resolve(
                current.style.as_deref(),
                run.paragraph_style.as_deref(),
                direct,
            )?;
            format.apply(&mut changed, &selected, text);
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

/// Properties that affect whether ordinary formatting will be visible.
#[derive(Default)]
struct Selection {
    cs: Option<bool>,
    rtl: Option<bool>,
    hidden: bool,
    hint: Option<properties::FontHint>,
}

impl Selection {
    fn inherit(&mut self, props: &Run) {
        self.cs = self.cs.or(props.complex_script);
        self.rtl = self.rtl.or(props.right_to_left);
        self.hint = self
            .hint
            .or_else(|| props.fonts.as_ref().and_then(|fonts| fonts.hint));
        // A style-level vanish is a toggle. Do not assume a run is
        // visible when more than one level can affect the toggle.
        self.hidden |= props.vanish == Some(true);
    }
}

struct RunStyles {
    catalog: Option<Catalog>,
    defaults: Selection,
}

impl RunStyles {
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
                defaults.hidden = flag(b"vanish") == Some(true);
                defaults.hint = tree
                    .child(mark, b"rFonts")
                    .and_then(|at| tree.elements[at].attribute(b"hint"))
                    .and_then(properties::FontHint::from_xml);
            }
        }
        Ok(Self { catalog, defaults })
    }

    fn resolve(
        &self,
        character: Option<&str>,
        paragraph: Option<&str>,
        mut selected: Selection,
    ) -> Result<Selection> {
        if let Some(catalog) = &self.catalog {
            for (id, kind) in [(character, Type::Character), (paragraph, Type::Paragraph)] {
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
                    let properties = catalog.run_properties(entry)?;
                    if properties
                        .invalid_properties()
                        .any(|k| matches!(k, "cs" | "rtl" | "vanish"))
                    {
                        return Err(complex());
                    }
                    selected.inherit(&properties);
                    next = entry.based_on().and_then(|key| catalog.get(key));
                }
            }
        }
        selected.cs = selected.cs.or(self.defaults.cs);
        selected.rtl = selected.rtl.or(self.defaults.rtl);
        selected.hint = selected.hint.or(self.defaults.hint);
        selected.hidden |= self.defaults.hidden;
        Ok(selected)
    }
}

impl Edit<Package> {
    /// Choose the earliest visible source. Unstyled insertions inherit the
    /// first paragraph. Visibility must also account for staged style edits.
    pub(super) fn replacement_source(&self, target: &Target, equal: bool) -> Result<usize> {
        let styles = self
            .related_part(super::super::styles::styles_relationship(self.is_strict()?))?
            .map(|(name, _)| self.part_payload(&name)?.ok_or_else(complex))
            .transpose()?;
        // XML names cannot contain references. The absence of this local
        // name rules out inherited hiding without indexing the styles part.
        let catalog = match styles {
            Some(xml)
                if std::str::from_utf8(&xml)
                    .map_err(|_| complex())?
                    .contains("vanish") =>
            {
                Some(Catalog::from_xml(xml)?)
            },
            _ => None,
        };
        let styles = RunStyles::new(catalog)?;
        if target.runs.is_empty() {
            if styles
                .resolve(None, target.first_style.as_deref(), Selection::default())?
                .hidden
            {
                return Err(complex());
            }
            return Ok(0);
        }
        for (index, run) in target.runs.iter().enumerate() {
            let hidden = match run.hidden {
                Some(hidden) => hidden,
                None => {
                    styles
                        .resolve(
                            run.character_style.as_deref(),
                            run.paragraph_style.as_deref(),
                            Selection::default(),
                        )?
                        .hidden
                },
            };
            if equal {
                // A match with the flattened text cannot prove equality
                // if any of its characters are invisible.
                if hidden {
                    return Err(complex());
                }
            } else if !hidden {
                return Ok(index);
            }
        }
        if equal { Ok(0) } else { Err(complex()) }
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

// Word's eastAsia font slot also covers ambiguous punctuation when the
// run requests an East Asian hint ([MS-OI29500] 2.1.88).
fn east_asian_font(c: char, hint: Option<properties::FontHint>) -> bool {
    let value = u32::from(c);
    matches!(value,0x1100..=0x11ff | 0x2f00..=0x9fff | 0xa000..=0xa4cf |
        0xac00..=0xd7af | 0xf900..=0xfaff | 0xfe30..=0xfe6f | 0xff00..=0xffef | 0x20000..=0x323af)
        || (hint == Some(properties::FontHint::EastAsia)
            && matches!(value,0xa0..=0x04ff | 0x1e00..=0x1eff | 0x2000..=0x27bf | 0x2e80..=0x2eff | 0xe000..=0xf8ff))
}
