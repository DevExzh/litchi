//! Preserve inline formatting on transfer. Only native underline patterns
//! and legacy size adjustments require a separate character projection.
use crate::package::Result;
use crate::parts::chp::{CharacterProperties, UnderlineStyle};
use crate::sprm::{Grpprl, SprmRef};
use crate::sprm_operations::{SPRM_C_ISTD, get_sprm_operation, get_sprm_type};

#[derive(Default, Clone, Copy, PartialEq, Eq)]
struct Adjustment {
    size: Option<u16>,
    underline: Option<UnderlineStyle>,
    unresolved: bool,
    ambiguous_reset: bool,
}

impl Adjustment {
    fn apply(&mut self, sp: &SprmRef<'_>) {
        match get_sprm_operation(sp.opcode) {
            0x3e => {
                if let Some(code) = sp.operand_byte() {
                    self.underline =
                        Some(UnderlineStyle::from_wire(code).unwrap_or(if code == 5 {
                            UnderlineStyle::Thick
                        } else {
                            UnderlineStyle::Single
                        }));
                }
            },
            0x43 | 0x49 => {
                if let Some(size) = sp.operand_word() {
                    self.size = Some(size);
                    self.unresolved = false;
                }
            },
            0x44 | 0x4d => self.unresolved |= sp.operand_bytes().iter().any(|b| *b != 0),
            0x32 => self.underline = Some(UnderlineStyle::None),
            0x33 => *self = Self::default(),
            _ => {},
        }
    }
    fn has_loss(self) -> bool {
        self.unresolved || self.ambiguous_reset
    }

    fn update(self, p: &mut CharacterProperties) {
        if self.unresolved {
            p.font_size = self.size;
        }
        if let Some(style) = self.underline {
            p.underline = style;
        }
    }
}

impl CharacterProperties {
    /// Decode style or numbering properties for transfer. A true flag
    /// indicates an inherited size or underline requiring a span check.
    ///
    /// # Errors
    ///
    /// Returns the format error if the character modifiers are invalid.
    pub fn for_conversion(group: &[u8]) -> Result<(Self, bool)> {
        let mut properties = Self::from_sprm(group)?;
        let mut adjustment = Adjustment::default();
        for sprm in Grpprl::parse(group)?
            .iter()
            .filter(|s| get_sprm_type(s.opcode) == 2)
        {
            adjustment.apply(&sprm);
        }
        let special = adjustment.unresolved
            || adjustment
                .underline
                .is_some_and(|u| u != properties.underline);
        adjustment.update(&mut properties);
        Ok((properties, special))
    }
}

impl crate::Document {
    /// Decode a style for transfer, returning whether its effective
    /// underline or size differs from its inline presentation.
    ///
    /// # Errors
    ///
    /// Returns the format error if a style cannot be decoded.
    pub fn conversion_style(
        &self,
        paragraph: Option<u16>,
        character: Option<u16>,
    ) -> Result<(CharacterProperties, bool)> {
        let Some(styles) = self.stylesheet() else {
            return Ok(Default::default());
        };
        let mut sprms = match paragraph {
            Some(id) => styles.resolve_paragraph_style_sprms(id)?.2,
            None => Vec::new(),
        };
        if let Some(id) = character {
            sprms.extend_from_slice(&styles.resolve_character_style_sprms(id)?.1);
        }
        CharacterProperties::for_conversion(&sprms)
    }

    /// Return conversion fragments only if an inline run requires different
    /// size or underline values. The flag also identifies a legacy size or
    /// a reset of underline formatting that cannot be transferred reliably.
    ///
    /// # Errors
    ///
    /// Returns the format error if a selected modifier cannot be decoded.
    pub fn conversion_spans(
        &self,
        run: &crate::Run,
        style: Option<u16>,
        inherited_adjustment: bool,
    ) -> Result<Vec<(crate::Run, bool)>> {
        let Some(full) = run.cp_range() else {
            return Ok(Vec::new());
        };
        let groups = self.character_groups(run);
        // Filter cheap negatives without assigning meaning to operand bytes.
        if !inherited_adjustment
            && !groups.clone().any(|(_, g)| {
                g.iter()
                    .any(|b| matches!(*b, 0x32 | 0x33 | 0x3e | 0x44 | 0x4d))
            })
        {
            return Ok(Vec::new());
        }
        let mut ranges = Vec::new();
        let mut base = None;
        let mut any_change = false;
        // Report uncertain ordering separately from the formatting used
        // for ordinary export, so the finding cannot split or restyle text.
        let mut uncertain_order = false;
        for (range, group) in groups {
            let modifiers = Grpprl::parse(group)?;
            let relevant = inherited_adjustment
                || modifiers.iter().any(|sp| {
                    get_sprm_type(sp.opcode) == 2
                        && matches!(
                            get_sprm_operation(sp.opcode),
                            0x32 | 0x33 | 0x3e | 0x44 | 0x4d
                        )
                });
            let mut adjustment = Adjustment::default();
            if relevant {
                let baseline = match base {
                    Some(b) => b,
                    None => {
                        let mut b = Adjustment::default();
                        if let Some((styles, id)) = self.stylesheet().zip(style) {
                            for sp in
                                Grpprl::parse(&styles.resolve_paragraph_style_sprms(id)?.2)?.iter()
                            {
                                b.apply(&sp);
                            }
                        }
                        base = Some(b);
                        b
                    },
                };
                adjustment = baseline;
                let mut direct_line = false;
                let mut selected_style = false;
                let mut conflict = false;
                let mut after_reset = false;
                for sp in modifiers.iter().filter(|sp| get_sprm_type(sp.opcode) == 2) {
                    if sp.opcode == SPRM_C_ISTD {
                        // Writer can keep an earlier direct KUL when the
                        // selected style has no underline of its own.
                        uncertain_order |= direct_line || after_reset;
                        selected_style = true;
                        adjustment = baseline;
                        if let Some((styles, id)) = self.stylesheet().zip(sp.operand_word()) {
                            for c in
                                Grpprl::parse(&styles.resolve_character_style_sprms(id)?.1)?.iter()
                            {
                                adjustment.apply(&c);
                            }
                        }
                    } else {
                        match get_sprm_operation(sp.opcode) {
                            0x3e => {
                                let line = sp.operand_byte().and_then(UnderlineStyle::from_wire);
                                uncertain_order |= selected_style && line.is_none();
                                if after_reset {
                                    // Only the simple reset followed by one
                                    // known line is independent of the other
                                    // modifiers. Even a colour before that line
                                    // can attach to a different item in Writer.
                                    uncertain_order |= modifiers.iter().nth(2).is_some();
                                    // A matching style can suppress the new
                                    // line and reintroduce its inherited colour.
                                    conflict |= line.is_none()
                                        || (line != Some(UnderlineStyle::None)
                                            && line == adjustment.underline);
                                }
                                direct_line = true;
                                adjustment.apply(&sp);
                            },
                            reset @ (0x32 | 0x33) => {
                                // Writer can retain a preceding KUL (including
                                // explicit off) across CDefault or CPlain.
                                // Keep the inline projection in that case.
                                after_reset = true;
                                conflict |= reset == 0x33 && adjustment.unresolved;
                                conflict |= (direct_line || selected_style)
                                    && [baseline.underline, adjustment.underline]
                                        .into_iter()
                                        .flatten()
                                        .any(|u| u != UnderlineStyle::None);
                                if reset == 0x33 {
                                    adjustment = baseline;
                                } else {
                                    adjustment.underline = baseline.underline;
                                }
                            },
                            _ => adjustment.apply(&sp),
                        }
                    }
                }
                if conflict {
                    adjustment.underline = None;
                    adjustment.ambiguous_reset = true;
                }
            }
            if !adjustment.unresolved {
                adjustment.size = None;
            }
            if adjustment.underline == Some(run.underline_style()) {
                adjustment.underline = None;
            }
            any_change |= adjustment.has_loss() || adjustment.underline.is_some();
            if let Some((prior, previous)) = ranges.last_mut()
                && *previous == adjustment
            {
                *prior = crate::CpRange::cover(*prior, range);
            } else {
                ranges.push((range, adjustment));
            }
        }
        if !any_change {
            return Ok(if uncertain_order {
                vec![(run.clone(), true)]
            } else {
                Vec::new()
            });
        }
        let mut parts = Vec::with_capacity(ranges.len());
        let text = run.text()?;
        let mut start = 0;
        let mut cp = full.start();
        for (range, adjustment) in ranges {
            let mut end = start;
            for ch in text[start..].chars() {
                if cp >= range.end() {
                    break;
                }
                cp = cp.saturating_add(ch.len_utf16() as u32);
                end += ch.len_utf8();
            }
            if end > start {
                let mut properties = run.properties().clone();
                adjustment.update(&mut properties);
                parts.push((
                    run.export_part(&text[start..end], range, properties),
                    adjustment.has_loss(),
                ));
                start = end;
            }
        }
        if start != text.len() || parts.is_empty() {
            return Ok(vec![(run.clone(), true)]);
        }
        if uncertain_order {
            parts[0].1 = true;
        }
        Ok(parts)
    }
}
