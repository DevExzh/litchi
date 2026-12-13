//! Writer imports a line and its colour as one item. A words-only
//! underline additionally sets word mode, which a later line cannot clear.
use super::verification::unsupported;
use crate::package::Result;
use crate::parts::chp::{CharacterColor, UnderlineStyle};
use crate::parts::styles::{StyleKind, StyleSheet};
use crate::sprm::{Grpprl, Sprm, SprmRef};
use crate::sprm_operations::{SPRM_C_CV_UL, SPRM_C_ISTD, SPRM_C_KUL};

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct WriterUnderline {
    pub code: Option<u8>,
    pub color: Option<CharacterColor>,
    pub words: bool,
}

impl WriterUnderline {
    // A colour operand affects only an open underline in the same UPX
    // or direct group. An inherited item is not open in a child style.
    fn apply(&mut self, sp: &SprmRef<'_>) -> Result<()> {
        match sp.opcode {
            SPRM_C_KUL => {
                let code = sp.operand_byte().ok_or_else(|| unsupported("underline"))?;
                self.code = Some(code);
                self.words |= code == 2;
                self.color = None;
            },
            SPRM_C_CV_UL if self.code.is_some() => {
                self.color = match sp.operand_bytes() {
                    [r, g, b, 0] => Some(CharacterColor::Rgb(*r, *g, *b)),
                    [_, _, _, 0xff] => None,
                    _ => return Err(unsupported("underlineColor")),
                };
            },
            _ => {},
        }
        Ok(())
    }

    fn overlay(&mut self, other: Self) {
        if other.code.is_some() {
            self.code = other.code;
            self.color = other.color;
        }
        self.words |= other.words;
    }

    fn layer(&mut self, group: &[u8]) -> Result<()> {
        let mut local = Self::default();
        for sp in Grpprl::parse(group)?.iter() {
            local.apply(&sp)?;
        }
        self.overlay(local);
        Ok(())
    }

    fn style(
        &mut self,
        sheet: Option<&StyleSheet>,
        index: Option<u16>,
        kind: StyleKind,
    ) -> Result<()> {
        if let Some((sheet, index)) = sheet.zip(index)
            && let Some(style) = sheet.get(index).filter(|s| s.kind == kind)
        {
            for layer in sheet.style_chain(style) {
                if let Some(group) = layer.character_properties() {
                    self.layer(group)?;
                }
            }
        }
        Ok(())
    }

    pub(super) fn resolve(
        sheet: Option<&StyleSheet>,
        paragraph: Option<u16>,
        group: &[u8],
        table: &[u8],
    ) -> Result<Self> {
        let mut base = Self::default();
        if !table.is_empty() {
            base.layer(table)?;
        }
        base.style(sheet, paragraph, StyleKind::Paragraph)?;
        let mut direct = Self::default();
        let mut displayed = base;
        for sp in Grpprl::parse(group)?.iter() {
            match sp.opcode {
                SPRM_C_ISTD => {
                    displayed = base;
                    displayed.overlay(direct);
                    displayed.style(sheet, sp.operand_word(), StyleKind::Character)?;
                },
                SPRM_C_KUL | SPRM_C_CV_UL => {
                    direct.apply(&sp)?;
                    displayed.overlay(direct);
                },
                _ => {},
            }
        }
        Ok(displayed)
    }

    pub(super) fn matches(self, style: UnderlineStyle) -> bool {
        self.code.unwrap_or(0) == style.wire_code()
            && self.words == (style == UnderlineStyle::WordsOnly)
    }
}

pub(crate) enum UnderlineEdit {
    Unchanged,
    Semantic,
    Patched,
}

/// Replace the last active KUL in place. An underline inherited from
/// a style needs a new local item, including its colour. Never move
/// existing operands, including the before image of a formatting change.
pub(crate) fn set_pattern(
    styles: Option<&StyleSheet>,
    paragraph: Option<u16>,
    table: &[u8],
    group: &[u8],
    sprms: &[Sprm],
    active: usize,
    pattern: UnderlineStyle,
) -> Result<Vec<u8>> {
    check_selection(group, pattern)?;
    let native = super::resolution::resolve_with_table(styles, paragraph, group, false, table)?;
    let office = WriterUnderline::resolve(styles, paragraph, group, table)?;
    if native.has_underline_style(pattern) && office.matches(pattern) {
        return Ok(group.to_vec());
    }
    let color = native
        .properties
        .underline_color
        .filter(|c| *c != CharacterColor::Automatic);
    if color != office.color {
        return Err(unsupported("underlineColor"));
    }
    let mut updated = group.to_vec();
    let insert = if let Some(sp) = sprms
        .iter()
        .rfind(|s| s.offset >= active && s.opcode == SPRM_C_KUL)
    {
        updated[sp.offset + 2] = pattern.wire_code();
        sp.offset + sp.size
    } else {
        updated.extend(SPRM_C_KUL.to_le_bytes());
        updated.push(pattern.wire_code());
        updated.len()
    };
    if let Some(CharacterColor::Rgb(red, green, blue)) = color
        && !sprms
            .iter()
            .any(|s| s.offset >= insert && s.opcode == SPRM_C_CV_UL)
    {
        let [lo, hi] = SPRM_C_CV_UL.to_le_bytes();
        updated.splice(insert..insert, [lo, hi, red, green, blue, 0]);
    }
    if updated.len() > 255 {
        return Err(unsupported("underline"));
    }
    Ok(updated)
}

/// Writer can close an open underline at a style switch and attach the
/// next colour to a different item. Neither moving nor appending an operand
/// is safe in that context. A complete explicit line after the last switch
/// can still prove an unchanged repeat of a successful assignment.
pub(super) fn check_selection(group: &[u8], pattern: UnderlineStyle) -> Result<()> {
    let mut selected = false;
    let mut line = None;
    let mut color = false;
    let mut words = false;
    let mut ambiguous = false;
    for sp in Grpprl::parse(group)?.iter() {
        match sp.opcode {
            SPRM_C_ISTD => {
                selected = true;
                ambiguous |= color || words;
                line = None;
            },
            SPRM_C_KUL => {
                ambiguous |= color || words;
                line = sp.operand_byte();
                words |= line == Some(2);
            },
            SPRM_C_CV_UL => {
                ambiguous |= line.is_none() || color;
                color = true;
            },
            0x2a32 | 0x2a33 | 0x2a83 => line = None,
            _ => {},
        }
    }
    if selected && (color || words) && (ambiguous || line != Some(pattern.wire_code())) {
        return Err(unsupported(if color {
            "underlineColor"
        } else {
            "wordMode"
        }));
    }
    Ok(())
}
