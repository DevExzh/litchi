//! Resolve an explicitly requested formatting operation over the stored
//! character groups. The ordinary reader selects and groups runs before
//! any of these decisions are made.
use super::toggles::{OfficeToggles, TOGGLES};
use crate::package::Result;
use crate::parts::chp::{CharacterProperties, UnderlineStyle};
use crate::parts::styles::{StyleKind, StyleSheet};
use crate::sprm::{Grpprl, SprmRef};
use crate::sprm_operations::{SPRM_C_ISTD, get_sprm_operation, get_sprm_type};

bitflags::bitflags! {
    /// Run attributes whose stored modifiers need checking before skipping an edit.
    #[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
    pub struct FormatChecks: u16 {
        const BOLD = 1 << 0;
        const ITALIC = 1 << 1;
        const HIDDEN = 1 << 2;
        const DOUBLE_STRIKE = 1 << 3;
        const UNDERLINE = 1 << 4;
        const HIGHLIGHT = 1 << 5;
        const SIZE = 1 << 6;
        const SPACING = 1 << 7;
        const COLOR = 1 << 8;
        const FONT = 1 << 9;
        const STYLE = 1 << 10;
        const LATIN_LANGUAGE = 1 << 11;
        const EAST_ASIAN_LANGUAGE = 1 << 12;
        const COMPLEX_SCRIPT_LANGUAGE = 1 << 13;
    }
}

/// Resolved values and edit checks for one physical span of a DOC run.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct RunFormatting {
    pub(crate) properties: CharacterProperties,
    pub(crate) legacy_complex_script_language: bool,
    pub(crate) ordered: FormatChecks,
    // The complete direct group, independent of the resolved style state.
    mentioned: FormatChecks,
    literal: FormatChecks,
    masked_latin: Option<u16>,
    pub(crate) toggles: super::toggles::ToggleValues,
    /// Nonliteral direct toggles require exact byte-patch undo.
    pub(crate) relative: FormatChecks,
    /// A legacy size adjustment after the last reliable absolute size.
    pub(crate) unresolved_size: bool,
    /// Native KUL when the resolved style is only a visual approximation.
    pub(crate) unmodeled_underline: Option<u8>,
}

impl RunFormatting {
    /// Attributes for which the modifier sequence prevents a safe no-op.
    #[must_use]
    pub fn ordered_format_checks(&self) -> FormatChecks {
        self.ordered | self.toggles.checks() | (self.mentioned - self.literal)
    }
}

impl RunFormatting {
    /// Character values after resolving this span's style and direct modifiers.
    #[must_use]
    pub fn properties(&self) -> &CharacterProperties {
        &self.properties
    }

    /// Whether a final literal for this property follows all relevant
    /// style selections, resets and relative operands in this span.
    #[must_use]
    pub fn has_literal(&self, property: FormatChecks) -> bool {
        self.literal.contains(property)
    }

    /// Whether the selected character style prevents this language
    /// from taking effect even with a final language assignment.
    #[must_use]
    pub fn masks_latin_language(&self, language: u16) -> bool {
        self.masked_latin == Some(language)
    }

    /// Whether the direct operands and both style interpretations permit
    /// skipping an assignment of this Boolean value.
    #[must_use]
    pub fn has_toggle_value(&self, property: FormatChecks, value: bool) -> bool {
        self.toggles.matches(property, value) && !self.ordered_format_checks().contains(property)
    }

    /// Direct relative operands need an exact byte patch for undo.
    #[must_use]
    pub fn relative_toggles(&self) -> FormatChecks {
        self.relative
    }

    /// Whether the underline is an exact match for the requested pattern.
    #[must_use]
    pub fn has_underline_style(&self, style: UnderlineStyle) -> bool {
        self.unmodeled_underline.is_none() && self.properties.underline == style
    }

    /// Whether a legacy spelling of the complex-script language must be replaced.
    #[must_use]
    pub fn has_legacy_complex_script_language(&self) -> bool {
        self.legacy_complex_script_language
    }

    fn defaults(properties: &CharacterProperties) -> Self {
        let native = toggle_values(properties);
        Self {
            properties: properties.clone(),
            toggles: super::toggles::ToggleValues::literal(native),
            ..Self::default()
        }
    }
}

pub(crate) fn toggle_values(style: &CharacterProperties) -> FormatChecks {
    let mut toggles = FormatChecks::empty();
    toggles.set(FormatChecks::BOLD, style.is_bold == Some(true));
    toggles.set(FormatChecks::ITALIC, style.is_italic == Some(true));
    toggles.set(
        FormatChecks::HIDDEN,
        style.is_vanish.or(style.is_hidden) == Some(true),
    );
    toggles.set(
        FormatChecks::DOUBLE_STRIKE,
        style.is_double_strikethrough == Some(true),
    );
    toggles
}

struct Layer<'a> {
    paragraph: Option<&'a RunFormatting>,
    reference: FormatChecks,
    direct: FormatChecks,
    office: Option<OfficeToggles>,
}

impl<'a> Layer<'a> {
    fn style(edit: bool) -> Self {
        Self {
            paragraph: None,
            reference: FormatChecks::empty(),
            direct: FormatChecks::empty(),
            office: edit.then(OfficeToggles::default),
        }
    }
    // Readers can retain a direct value or character style across a
    // reset. Only a difference from the paragraph baseline makes the
    // resulting property ambiguous. A style switch can affect every key.
    #[cold]
    fn reset_checks(&self, source: &RunFormatting) -> FormatChecks {
        if self.direct.is_empty() {
            return FormatChecks::empty();
        }
        let empty = RunFormatting::default();
        let before = &source.properties;
        let inherited = self.paragraph.unwrap_or(&empty);
        let base = &inherited.properties;
        let mut changed = FormatChecks::empty();
        changed.set(
            FormatChecks::UNDERLINE,
            before.underline != base.underline
                || source.unmodeled_underline != inherited.unmodeled_underline,
        );
        changed.set(FormatChecks::HIGHLIGHT, before.highlight != base.highlight);
        changed.set(FormatChecks::SIZE, before.font_size != base.font_size);
        changed.set(
            FormatChecks::SPACING,
            before.char_spacing.unwrap_or(0) != base.char_spacing.unwrap_or(0),
        );
        changed.set(FormatChecks::COLOR, before.color != base.color);
        changed.set(FormatChecks::FONT, before.font_index != base.font_index);
        changed.set(FormatChecks::STYLE, before.style_index != base.style_index);
        changed.set(
            FormatChecks::LATIN_LANGUAGE,
            before.language_id != base.language_id,
        );
        changed.set(
            FormatChecks::EAST_ASIAN_LANGUAGE,
            before.language_id_fe != base.language_id_fe,
        );
        changed.set(
            FormatChecks::COMPLEX_SCRIPT_LANGUAGE,
            before.language_id_bidi != base.language_id_bidi
                || source.legacy_complex_script_language
                    != inherited.legacy_complex_script_language,
        );
        if self.direct.contains(FormatChecks::STYLE) {
            changed
        } else {
            changed & self.direct
        }
    }

    fn assign(&mut self, span: &mut RunFormatting, property: FormatChecks) {
        self.direct.insert(property);
        span.ordered.remove(property);
    }

    // Freeze the reference for all operands in one UPX. The child style
    // receives the result only after the entire parent has been evaluated.
    fn style_chain(
        &mut self,
        span: &mut RunFormatting,
        styles: &StyleSheet,
        index: u16,
        kind: StyleKind,
    ) -> Result<()> {
        let Some(style) = styles.get(index).filter(|s| s.kind == kind) else {
            if let Some(office) = &mut self.office {
                office.unsupported();
            }
            return Ok(());
        };
        // A character style inherits its relative references from its own
        // base style. Omitted display properties still inherit the paragraph.
        let mut inherited = FormatChecks::empty();
        for style in styles.style_chain(style) {
            let Some(group) = style.character_properties() else {
                continue;
            };
            self.reference = inherited;
            self.direct = FormatChecks::empty();
            if let Some(office) = &mut self.office {
                office.begin_style();
            }
            self.apply_group(span, group)?;
            let defined = self.direct & TOGGLES;
            inherited = (inherited - defined) | (toggle_values(&span.properties) & defined);
        }
        Ok(())
    }

    fn apply_group(&mut self, span: &mut RunFormatting, group: &[u8]) -> Result<()> {
        for sprm in Grpprl::parse(group)?
            .iter()
            .filter(|sp| get_sprm_type(sp.opcode) == 2)
        {
            self.apply(span, &sprm)?;
        }
        Ok(())
    }

    fn apply(&mut self, span: &mut RunFormatting, sprm: &SprmRef<'_>) -> Result<()> {
        let op = get_sprm_operation(sprm.opcode);
        let flag = match op {
            0x35 => FormatChecks::BOLD,
            0x36 => FormatChecks::ITALIC,
            0x3c => FormatChecks::HIDDEN,
            0x53 => FormatChecks::DOUBLE_STRIKE,
            _ => FormatChecks::empty(),
        };
        if !flag.is_empty()
            && let Some(operand) = sprm.operand_byte()
        {
            self.assign(span, flag);
            if let Some(office) = &mut self.office {
                office.apply(flag, operand);
            }
            span.relative
                .set(flag, self.paragraph.is_some() && operand > 1);
            let value = Some(match operand {
                1 => true,
                0x80 => self.reference.contains(flag),
                0x81 => !self.reference.contains(flag),
                _ => false,
            });
            let p = &mut span.properties;
            match op {
                0x35 => p.is_bold = value,
                0x36 => p.is_italic = value,
                0x3c => p.is_vanish = value,
                _ => p.is_double_strikethrough = value,
            }
            return Ok(());
        }
        match op {
            0x32 | 0x33 => {
                let changed = self.reset_checks(span);
                let empty = RunFormatting::default();
                let base = self.paragraph.unwrap_or(&empty);
                if op == 0x33 {
                    let mut reset = base.clone();
                    reset.properties.preserve_style_state(&mut span.properties);
                    reset.properties.symbol = span.properties.symbol;
                    reset.ordered |= changed | span.ordered;
                    reset.relative = FormatChecks::empty();
                    *span = reset;
                    self.direct = FormatChecks::empty();
                } else {
                    let affected = FormatChecks::BOLD
                        | FormatChecks::ITALIC
                        | FormatChecks::HIDDEN
                        | FormatChecks::UNDERLINE
                        | FormatChecks::COLOR;
                    span.ordered |= changed & affected;
                    self.direct.remove(affected);
                    span.relative.remove(affected);
                    let p = &mut span.properties;
                    let b = &base.properties;
                    p.is_bold = b.is_bold.or(Some(false));
                    p.is_italic = b.is_italic.or(Some(false));
                    p.is_strikethrough = b.is_strikethrough.or(Some(false));
                    p.is_vanish = b.is_vanish.or(Some(false));
                    p.underline = b.underline;
                    span.unmodeled_underline = base.unmodeled_underline;
                    p.color = b.color;
                }
                return Ok(());
            },
            0x37 => {
                if let Some(office) = &mut self.office {
                    office.single_strike();
                }
            },
            0x3e => {
                if let Some(code) = sprm.operand_byte() {
                    self.assign(span, FormatChecks::UNDERLINE);
                    let style = UnderlineStyle::from_wire(code);
                    span.unmodeled_underline = style.is_none().then_some(code);
                    span.properties.underline = style.unwrap_or(if code == 5 {
                        UnderlineStyle::Thick
                    } else {
                        UnderlineStyle::Single
                    });
                }
                return Ok(());
            },
            0x43 => {
                self.assign(span, FormatChecks::SIZE);
                span.unresolved_size = false;
            },
            // A legacy step increment depends on the host font-size table.
            // A signed multiplier can also be ignored by a current reader.
            // Keep the last known size until another absolute assignment.
            0x44 | 0x4d => {
                if sprm.operand_bytes().iter().any(|b| *b != 0) {
                    span.ordered.insert(FormatChecks::SIZE);
                    span.unresolved_size = true;
                }
                return Ok(());
            },
            0x3f | 0x46 | 0x49 | 0x4a => span.ordered.insert(FormatChecks::SIZE),
            0x0c => self.assign(span, FormatChecks::HIGHLIGHT),
            0x30 => self.assign(span, FormatChecks::STYLE),
            0x3d | 0x4f => self.assign(span, FormatChecks::FONT),
            0x40 => self.assign(span, FormatChecks::SPACING),
            0x41 | 0x6d | 0x73 => self.assign(span, FormatChecks::LATIN_LANGUAGE),
            0x42 | 0x70 => self.assign(span, FormatChecks::COLOR),
            0x5f => {
                self.assign(span, FormatChecks::COMPLEX_SCRIPT_LANGUAGE);
                span.legacy_complex_script_language = sprm.opcode == 0x4a5f;
            },
            0x6e | 0x74 => self.assign(span, FormatChecks::EAST_ASIAN_LANGUAGE),
            0x31 | 0x47 | 0x4c => {
                if let Some(office) = &mut self.office {
                    office.unsupported();
                }
                span.ordered = FormatChecks::all() - TOGGLES;
            },
            0..=0x0a
            | 0x0e
            | 0x11
            | 0x15..=0x18
            | 0x1a
            | 0x34
            | 0x38..=0x3b
            | 0x45
            | 0x48
            | 0x4b
            | 0x4e
            | 0x50..=0x52
            | 0x54..=0x5e
            | 0x60..=0x6c
            | 0x6f
            | 0x71
            | 0x72
            | 0x75
            | 0x77
            | 0x82
            | 0x83
            | 0x85
            | 0x89 => {},
            _ => {
                if let Some(office) = &mut self.office {
                    office.unsupported();
                }
            },
        }
        CharacterProperties::apply_sprm(&mut span.properties, sprm, &mut Default::default())
    }
}

impl CharacterProperties {
    // Both a character style switch and sprmCPlain leave revision, field
    // and object information intact (MS-DOC 2.6.1).
    pub(crate) fn preserve_style_state(&mut self, previous: &mut Self) {
        self.properties_preserved_for_revision = previous.properties_preserved_for_revision;
        self.preserved_properties_for_revision = previous.preserved_properties_for_revision.take();
        self.is_revision_deleted = previous.is_revision_deleted;
        self.deletion_author_index = previous.deletion_author_index;
        self.deletion_timestamp = previous.deletion_timestamp;
        self.deletion_revision_id = previous.deletion_revision_id;
        self.deletion_revision_save_id = previous.deletion_revision_save_id;
        self.is_bidi = previous.is_bidi;
        self.is_complex_scripts = previous.is_complex_scripts;
        self.is_revision_inserted = previous.is_revision_inserted;
        self.revision_author_index = previous.revision_author_index;
        self.revision_timestamp = previous.revision_timestamp;
        self.revision_id = previous.revision_id;
        self.is_spec = previous.is_spec;
        self.is_data = previous.is_data;
        self.is_ole2 = previous.is_ole2;
        self.is_obj = previous.is_obj;
        self.pic_offset = previous.pic_offset;
        self.obj_offset = previous.obj_offset;
        self.has_formatting_revision = previous.has_formatting_revision;
        self.formatting_revision_author_index = previous.formatting_revision_author_index;
        self.formatting_revision_timestamp = previous.formatting_revision_timestamp;
        self.script_hint = previous.script_hint;
        self.highlight = previous.highlight;
        self.insertion_revision_save_id = previous.insertion_revision_save_id;
        self.formatting_revision_save_id = previous.formatting_revision_save_id;
        self.display_field_revision = previous.display_field_revision.take();
    }
}

pub(crate) fn resolve(
    styles: Option<&StyleSheet>,
    paragraph: Option<u16>,
    group: &[u8],
    edit: bool,
) -> Result<RunFormatting> {
    let mut base = RunFormatting::default();
    let mut inherited = Layer::style(edit);
    if let Some((styles, index)) = styles.zip(paragraph) {
        inherited.style_chain(&mut base, styles, index, StyleKind::Paragraph)?;
    }
    let mut current = base.clone();
    let mut direct = Layer {
        paragraph: Some(&base),
        reference: toggle_values(&base.properties),
        direct: FormatChecks::empty(),
        office: inherited.office.map(OfficeToggles::run),
    };
    for sprm in Grpprl::parse(group)?
        .iter()
        .filter(|s| get_sprm_type(s.opcode) == 2)
    {
        if sprm.opcode == SPRM_C_ISTD
            && let Some(index) = sprm.operand_word()
        {
            let mut styled = base.clone();
            let mut layer = Layer::style(edit);
            if let Some(styles) = styles {
                layer.style_chain(&mut styled, styles, index, StyleKind::Character)?;
            } else if let Some(office) = &mut layer.office {
                office.unsupported();
            }
            if let Some((office, style)) = direct.office.as_mut().zip(layer.office) {
                office.select(style);
            }
            styled.properties.style_index = Some(index);
            styled
                .properties
                .preserve_style_state(&mut current.properties);
            direct.reference = toggle_values(&styled.properties);
            direct.direct = FormatChecks::STYLE;
            current = styled;
        } else {
            direct.apply(&mut current, &sprm)?;
        }
    }
    if let Some(office) = direct.office {
        current.toggles = office.resolve(toggle_values(&current.properties));
        current.check_operands(styles, base.properties.language_id, group)?;
    }
    Ok(current)
}

impl crate::Document {
    /// Resolve each stored character group for a formatting assignment.
    /// A visible run can straddle several groups with different raw operands.
    ///
    /// # Errors
    ///
    /// Returns the format error if the selected modifiers cannot be decoded.
    pub fn formatting_spans(&self, run: &crate::Run) -> Result<Vec<RunFormatting>> {
        let style = self.formatting_paragraph(run)?.and_then(|p| p.style_index);
        let mut spans = Vec::new();
        for (_, group) in self.character_groups(run) {
            let mut span = resolve(self.stylesheet(), style, group, true)?;
            // A purely inherited value must also be visible through the
            // original inline projection before an edit can be skipped.
            span.ordered |= toggle_values(run.properties()) ^ toggle_values(&span.properties);
            spans.push(span);
        }
        if spans.is_empty() {
            spans.push(RunFormatting::defaults(run.properties()));
        }
        Ok(spans)
    }
}

/// Values requested by a typed run-format query, independently of the
/// character properties the inline reader uses for run boundaries.
#[derive(Debug, Clone, Copy)]
pub struct RunValues {
    /// Bold.
    pub bold: Option<bool>,
    /// Italic.
    pub italic: Option<bool>,
    /// Hidden text.
    pub hidden: Option<bool>,
    /// Double strike.
    pub double_strike: Option<bool>,
    /// Underline pattern.
    pub underline: UnderlineStyle,
    /// Last known font size in half-points.
    pub size: Option<u16>,
    /// Font table index for ASCII text.
    pub font: Option<u16>,
    /// Text colour.
    pub color: Option<(u8, u8, u8)>,
    /// Highlight colour.
    pub highlight: Option<crate::parts::chp::HighlightColor>,
    /// Character spacing in twips.
    pub spacing: Option<i16>,
    /// Latin, East Asian and complex-script language identifiers.
    pub languages: [Option<u16>; 3],
}

impl From<&CharacterProperties> for RunValues {
    fn from(p: &CharacterProperties) -> Self {
        Self {
            bold: p.is_bold,
            italic: p.is_italic,
            hidden: p.is_vanish.or(p.is_hidden),
            double_strike: p.is_double_strikethrough,
            underline: p.underline,
            size: p.font_size,
            font: p.font_index,
            color: p.color,
            highlight: p.highlight,
            spacing: p.char_spacing,
            languages: [p.language_id, p.language_id_fe, p.language_id_bidi],
        }
    }
}

impl crate::Document {
    /// Run-property queries retain the inline view, including table styles.
    /// Resolve the additional spacing and proofing fields separately. For
    /// an explicit underline, use the stored KUL for exact token round trips.
    ///
    /// # Errors
    ///
    /// Returns the format error if the selected modifiers cannot be decoded.
    pub fn run_values(&self, run: &crate::Run) -> Result<RunValues> {
        let paragraph = self.formatting_paragraph(run)?;
        // A table style can include conditional row and column formatting.
        // The inline reader has already applied that complete cascade.
        if paragraph.is_some_and(|p| p.in_table) {
            return Ok(RunValues::from(run.properties()));
        }
        if let Some((_, group)) = self.character_groups(run).next() {
            let style = paragraph.and_then(|p| p.style_index);
            let span = resolve(self.stylesheet(), style, group, false)?;
            let mut values = RunValues::from(run.properties());
            let explicit = RunValues::from(&span.properties);
            values.spacing = explicit.spacing;
            values.languages = explicit.languages;
            if Grpprl::parse(group)?
                .iter()
                .any(|sp| sp.opcode == crate::sprm_operations::SPRM_C_KUL)
            {
                values.underline = explicit.underline;
            }
            return Ok(values);
        }
        Ok(RunValues::from(run.properties()))
    }
}

impl RunFormatting {
    // Style selection and resets may hide an operand without cancelling
    // its effect in another reader. Only a later literal proves the value.
    fn check_operands(
        &mut self,
        styles: Option<&StyleSheet>,
        paragraph_latin: Option<u16>,
        group: &[u8],
    ) -> Result<()> {
        use crate::sprm_operations as op;
        use FormatChecks as F;

        let mut latin = paragraph_latin;
        let mut rgb = None;
        for sp in Grpprl::parse(group)?
            .iter()
            .filter(|sp| get_sprm_type(sp.opcode) == 2)
        {
            let code = get_sprm_operation(sp.opcode);
            let property = match code {
                0x30 | 0x31 | 0x32 | 0x33 | 0x47 | 0x4c => {
                    self.mentioned = F::all();
                    self.literal = F::empty();
                    if sp.opcode == SPRM_C_ISTD {
                        self.literal.insert(F::STYLE);
                        if let Some((sheet, index)) = styles.zip(sp.operand_word()) {
                            self.masked_latin = masked_latin(sheet, index, paragraph_latin, latin)?;
                        }
                    }
                    continue;
                },
                0x83 if sp.operand_byte() == Some(1) => {
                    // A saved literal belongs to the revision's before image.
                    self.literal = F::empty();
                    continue;
                },
                0x35 => F::BOLD,
                0x36 => F::ITALIC,
                0x37 | 0x53 => F::DOUBLE_STRIKE,
                0x0c => F::HIGHLIGHT,
                0x3e => F::UNDERLINE,
                0x3d | 0x4f => F::FONT,
                0x3f | 0x43 | 0x44 | 0x46 | 0x49 | 0x4a | 0x4d => F::SIZE,
                0x40 => F::SPACING,
                0x41 | 0x6d | 0x73 => {
                    if matches!(code, 0x6d | 0x73) {
                        latin = sp.operand_word();
                    }
                    F::LATIN_LANGUAGE
                },
                0x5f => F::COMPLEX_SCRIPT_LANGUAGE,
                0x6e | 0x74 => F::EAST_ASIAN_LANGUAGE,
                0x42 => F::COLOR,
                0x70 => {
                    rgb = sp.operand_dword();
                    F::COLOR
                },
                0x3c => F::HIDDEN,
                _ => continue,
            };
            self.mentioned.insert(property);
            let literal = match code {
                0x35 | 0x36 | 0x3c | 0x53 => matches!(sp.operand_byte(), Some(0 | 1)),
                0x37 | 0x3d | 0x3f | 0x41 | 0x44 | 0x46 | 0x49 | 0x4a | 0x4d => false,
                0x5f => sp.opcode == op::SPRM_C_LID_BI,
                0x40 => sp.opcode == op::SPRM_C_DXA_SPACE,
                // Writer can retain an earlier RGB value across an indexed
                // color reset. A matching automatic fallback is unambiguous.
                0x42 => rgb.is_none() || (rgb == Some(u32::MAX) && sp.operand_byte() == Some(0)),
                _ => true,
            };
            self.literal.set(property, literal);
        }
        Ok(())
    }
}

// Writer can discard a post-selection language as redundant when it
// matches the language before sprmCIstd. An active character-style LID
// then wins. The older sprmCLid is not a character-style LID in Writer.
fn masked_latin(
    styles: &StyleSheet,
    index: u16,
    paragraph: Option<u16>,
    before: Option<u16>,
) -> Result<Option<u16>> {
    use crate::sprm_operations::{SPRM_C_RG_LID0, SPRM_C_RG_LID0_80};
    let Some(style) = styles.get(index).filter(|s| s.kind == StyleKind::Character) else {
        return Ok(None);
    };
    let mut selected = None;
    let mut changed = false;
    for layer in styles.style_chain(style) {
        if let Some(data) = layer.character_properties() {
            for sp in Grpprl::parse(data)?.iter() {
                if matches!(sp.opcode, SPRM_C_RG_LID0 | SPRM_C_RG_LID0_80) {
                    selected = sp.operand_word();
                    changed |= selected != paragraph;
                }
            }
        }
    }
    Ok(if changed && selected != before {
        before
    } else {
        None
    })
}
